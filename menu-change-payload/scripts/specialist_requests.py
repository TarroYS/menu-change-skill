#!/usr/bin/env python3
"""
specialist_requests.py — what the specialist asked for OUTSIDE price cells
==========================================================================

Standalone script. Dependencies: openpyxl only. Part 2, run first, on the
specialist-edited Price Comparison Report.

Usage:
    python specialist_requests.py <edited_report.xlsx> [--dir <content_dir>]

Reads two conventions the scripts cannot carry out themselves and hands them
to Wonka (part2.md §0b):

  * Dish Item, column B (Dish Name:Primary): a dish name with strikethrough —
    the whole cell or any part of it — = make that dish permanently
    unavailable.
  * Questionnaire, column I (Notes → Wonka): any note the specialist wrote =
    an instruction for Wonka, listed with its row's context (ID, dish,
    prices, Details). Only a report that has the "Details" column is read —
    in an older report column H "Notes" holds the script's own text.
  * Fried Specialty tab (2026-10-16): the Notes → Wonka column of its price
    tables (one note per dish and size) and the NOTES → WONKA box under them
    (instructions or formulas for the whole tab).
  * Since 2026-11-18, so that nothing the specialist typed is lost without a
    word: the Notes column of Modifier Summary and the Notes → Wonka column of
    the Price Rules tab (notes, like the Questionnaire's); anything typed in a
    column Part 1 did not make (Dish Item / Modifier Summary / Dish Code — a
    notes column the specialist added) = a note for Wonka with its row; and
    rows Part 1 did not make (a renamed dish / modifier, a row added by hand):
    listed as NOT READ — Part 2 cannot apply their prices.

Prices are NOT touched here: price edits (and x = remove a price) are applied
by action5 / modifier_rule_pricing apply as usual.

Writes the lists into <content_dir>/part2_summary.json (key
"specialist_requests", merged — the same file action5 / apply / part2_report
use) and prints them. Read-only on the report; ALWAYS exits 0.
"""
import argparse
import json
import os
import sys

try:
    from openpyxl import load_workbook
    from openpyxl.cell.rich_text import CellRichText
except ImportError:
    print("ERROR: openpyxl >= 3.1 required. Install: pip install openpyxl")
    sys.exit(1)


def _text(v):
    """Plain text of a cell value (rich text included)."""
    if v is None:
        return ''
    return str(v).strip()


def _strike(cell):
    """(struck?, struck part) — whole-cell strikethrough or any struck run."""
    v = cell.value
    if isinstance(v, CellRichText):
        parts = [str(b.text) for b in v
                 if not isinstance(b, str) and getattr(b.font, 'strike', False)]
        if parts:
            return True, ''.join(parts).strip()
    if cell.font is not None and cell.font.strike:
        return True, _text(v)
    return False, ''


def _unavailable(wb):
    """Dish Item rows whose dish name (column B) carries strikethrough."""
    tab = 'Dish Item' if 'Dish Item' in wb.sheetnames else ('price' if 'price' in wb.sheetnames else None)
    if tab is None:
        return []
    ws = wb[tab]
    hdr = [_text(c.value) for c in ws[1]]
    name_col = hdr.index('Dish Name:Primary') + 1 if 'Dish Name:Primary' in hdr else 2
    group_col = hdr.index('Dish Group') + 1 if 'Dish Group' in hdr else 1
    second_col = hdr.index('Dish Name:Secondary') + 1 if 'Dish Name:Secondary' in hdr else 3
    # why the dish was not live when the report was made (hidden, by row key)
    status = {}
    if '_ref_key:status' in hdr and '_ref_key:name' in hdr:
        sc, kc = hdr.index('_ref_key:status') + 1, hdr.index('_ref_key:name') + 1
        for r in range(2, ws.max_row + 1):
            if _text(ws.cell(row=r, column=sc).value):
                status[_text(ws.cell(row=r, column=kc).value)] = _text(ws.cell(row=r, column=sc).value)
    out = []
    for r in range(2, ws.max_row + 1):
        cell = ws.cell(row=r, column=name_col)
        name = _text(cell.value)
        if not name:
            continue
        struck, part = _strike(cell)
        if struck:
            st = status.get(name, '')
            out.append({'row': r, 'dish_group': _text(ws.cell(row=r, column=group_col).value),
                        'dish': name, 'secondary': _text(ws.cell(row=r, column=second_col).value),
                        'struck_text': part, 'partial': part != name,
                        'status_at_part1': st,
                        # only these reasons mean "not live" — a dish with limited hours, several
                        # versions or a shared name carries a status too, and IS live
                        'not_live_at_part1': any(p_.strip() in NOT_LIVE for p_ in st.split('+'))})
    return out


# action1's reasons a dish is NOT live (its other statuses — limited availability,
# several versions, name used by several dishes — are notes on a live dish)
NOT_LIVE = ('unavailable', 'no price')


# ── nothing typed outside the price cells is lost without a word ───────────
# Tabs whose rows Part 1 keys (hidden _ref_key:group / _ref_key:name) and
# whose columns it made (name columns + every column with a hidden _ref_).
KEYED_TABS = {
    'Dish Item': ('Dish Group', 'Dish Name:Primary', {'Dish Name:Secondary'}),
    'Modifier Summary': ('Modifier Group', 'Modifier Item', {'Price rules'}),
    'Dish Code': ('Dish Group', 'Dish Name:Primary', {'Dish Name:Secondary'}),
}
PAPER_SUFFIX = ' · paper'        # the Dish Code tab's read-only paper block


def _extra_columns(wb):
    """(notes, unread_rows) for the keyed tabs.
    notes — a cell with text in a column Part 1 did not make (the Modifier
            Summary 'Notes' column, or a column the specialist added): handed
            to Wonka as a note, with its row.
    unread_rows — rows Part 1 did not make: a dish / modifier whose name is not
            among the hidden row keys (renamed, or a row added by hand). Part 2
            finds the live item by that name, so their price cells cannot be
            applied — said here instead of dropped."""
    notes, unread = [], []
    for tab, (gh, nh, meta) in KEYED_TABS.items():
        if tab not in wb.sheetnames:
            continue
        ws = wb[tab]
        hdr = [_text(c.value) for c in ws[1]]
        if gh not in hdr or nh not in hdr or '_ref_key:name' not in hdr:
            continue                    # an older report: no row keys to judge by
        gc, nc = hdr.index(gh), hdr.index(nh)
        kn = hdr.index('_ref_key:name')
        made = {h[len('_ref_'):] for h in hdr if h.startswith('_ref_') and not h.startswith('_ref_key:')}
        first_hidden = min(i for i, h in enumerate(hdr) if h.startswith('_ref_'))
        last_col = max(len(hdr), ws.max_column)
        rows = [[c.value for c in row] for row in ws.iter_rows(min_row=2, max_col=last_col)]
        known = {_text(r[kn]) for r in rows if kn < len(r) and _text(r[kn])}
        visible = {_text(x[nc]) for x in rows if nc < len(x)}
        for ri, r in enumerate(rows, 2):
            name = _text(r[nc]) if nc < len(r) else ''
            group = _text(r[gc]) if gc < len(r) else ''
            if not name:
                continue                # a group header / label row
            if name not in known:
                was = _text(r[kn]) if kn < len(r) else ''
                typed = {hdr[i]: r[i] for i in range(min(len(hdr), len(r), first_hidden))
                         if hdr[i] in made and r[i] not in (None, '')}
                unread.append({'tab': tab, 'row': ri, 'group': group, 'name': name,
                               'was': was if was and was not in visible else '',
                               'values': {k: str(v) for k, v in typed.items()}})
            for ci in range(len(r)):
                h = hdr[ci] if ci < len(hdr) else ''
                if h in (gh, nh) or h in meta or h in made or h.startswith('_ref_') or h.endswith(PAPER_SUFFIX):
                    continue
                if first_hidden <= ci < len(hdr) and not h:
                    continue            # inside the hidden block
                note = _text(r[ci])
                if not note:
                    continue
                label = 'Notes' if h.lower().startswith('notes') else (f"column '{h}'" if h else 'an unlabelled column')
                notes.append({'tab': tab, 'row': ri, 'question_id': '', 'category': f'{tab} — {label}',
                              'dish_group': group, 'dish': name, 'current_price': None,
                              'expected_price': None, 'menu_price': None,
                              'details': (f"typed in {label} of the {tab} tab"
                                          + ('' if h.lower().startswith('notes') else
                                             ' — a column Part 1 did not make, so Part 2 does not read it '
                                             'as a price')),
                              'note': note})
    return notes, unread


RULES_TAB = 'Price Rules'


def _rule_notes(wb):
    """Notes → Wonka on the Price Rules tab: one note per rule row, with the
    rule it is about (Part 2 never changes a rule from that tab)."""
    if RULES_TAB not in wb.sheetnames:
        return []
    ws = wb[RULES_TAB]
    rows = [[c.value for c in row] for row in ws.iter_rows()]
    hi = next((i for i, r in enumerate(rows) if '_ref_key' in [_text(v) for v in r]), None)
    if hi is None:
        return []
    hdr = [_text(v) for v in rows[hi]]
    nc = next((i for i, h in enumerate(hdr) if h.lower().startswith('notes')), None)
    if nc is None:
        return []
    col = {h: i for i, h in enumerate(hdr) if h}
    out = []
    for ri in range(hi + 1, len(rows)):
        r = rows[ri]
        note = _text(r[nc]) if nc < len(r) else ''
        if not note:
            continue
        g = lambda h: _text(r[col[h]]) if h in col and col[h] < len(r) else ''
        what = ' · '.join(x for x in (g('Dish Group'), g('Dish'), g('Size'), g('Modifier Group'),
                                       g('Modifier Item'), g('With / No …')) if x) or 'every dish'
        out.append({'tab': RULES_TAB, 'row': ri + 1, 'question_id': f"rule #{g('#')}", 'category': 'Price rule note',
                    'dish_group': g('Dish Group'), 'dish': g('Dish'), 'current_price': r[col['Price']] if 'Price' in col else None,
                    'expected_price': None, 'menu_price': None,
                    'details': f"{g('Kind')} — {what} (raw {g('_ref_key').replace('|', ' row ')})", 'note': note})
    return out


RULE_WATCHED = ('Enabled', 'Price', 'Start price', 'From qty')


def _num_or_text(v):
    t = _text(v)
    try:
        return round(float(t.replace('$', '').replace(',', '')), 2)
    except ValueError:
        return t.lower()


def _rules_typed(wb):
    """Cells changed on the Price Rules tab (2026-11-18): the tab is for reference —
    Part 2 never writes a rule from it — so a changed Enabled / Price / Start
    price / From qty is NOT applied; each is listed so it is never lost without
    a word. Baselines (hidden _ref:<column>) are found by the row's '#'."""
    if RULES_TAB not in wb.sheetnames:
        return []
    ws = wb[RULES_TAB]
    rows = [[c.value for c in row] for row in ws.iter_rows()]
    hi = next((i for i, r in enumerate(rows) if '_ref_key' in [_text(v) for v in r]), None)
    if hi is None:
        return []
    hdr = [_text(v) for v in rows[hi]]
    col = {h: i for i, h in enumerate(hdr) if h}
    if '_ref:#' not in col or '#' not in col:
        return []                                   # made before 2026-11-18: nothing to compare with
    base = {_text(r[col['_ref:#']]): r for r in rows[hi + 1:] if col['_ref:#'] < len(r) and _text(r[col['_ref:#']])}
    out = []
    for ri in range(hi + 1, len(rows)):
        r = rows[ri]
        num = _text(r[col['#']]) if col['#'] < len(r) else ''
        b = base.get(num)
        if b is None:
            continue
        g = lambda h, row=r: _text(row[col[h]]) if h in col and col[h] < len(row) else ''
        for h in RULE_WATCHED:
            if h not in col or f'_ref:{h}' not in col:
                continue
            now = r[col[h]] if col[h] < len(r) else None
            was = b[col[f'_ref:{h}']] if col[f'_ref:{h}'] < len(b) else None
            if _num_or_text(now) == _num_or_text(was):
                continue
            what = ' · '.join(x for x in (g('Dish Group'), g('Dish'), g('Size'), g('Modifier Group'),
                                           g('Modifier Item'), g('With / No …')) if x) or 'every dish'
            out.append({'tab': RULES_TAB, 'row': ri + 1, 'rule': num, 'column': h,
                        'was': _text(was), 'now': _text(now) or '(emptied)', 'kind': g('Kind'),
                        'raw': g('_ref_key').replace('|', ' row '), 'what': what,
                        'where': g('Where to change it')})
    return out


def _notes(wb):
    """(notes, skipped_reason) — every Questionnaire row with a note in the
    Notes → Wonka column, with its context."""
    if 'Questionnaire' not in wb.sheetnames:
        return [], 'no Questionnaire tab'
    ws = wb['Questionnaire']
    hdr = [_text(c.value) for c in ws[1]]
    col = {h: i + 1 for i, h in enumerate(hdr) if h}
    notes_col = next((i + 1 for i, h in enumerate(hdr) if h.lower().startswith('notes')), None)
    if 'Details' not in col or notes_col is None:
        return [], ('report predates the Notes → Wonka column (its Notes column holds the '
                    "script's own text) — notes not read")

    def get(r, h):
        c = col.get(h)
        return ws.cell(row=r, column=c).value if c else None

    out = []
    for r in range(2, ws.max_row + 1):
        note = _text(ws.cell(row=r, column=notes_col).value)
        if not note:
            continue
        out.append({'row': r, 'question_id': _text(get(r, 'Question ID')),
                    'category': _text(get(r, 'Category')), 'dish_group': _text(get(r, 'Dish Group')),
                    'dish': _text(get(r, 'Dish Name')), 'current_price': get(r, 'Current Price'),
                    'expected_price': get(r, 'Expected Price'), 'menu_price': get(r, 'Menu Price'),
                    'details': _text(get(r, 'Details')), 'note': note})
    return out, None


FS_TAB = 'Fried Specialty'
FS_TABLES = ('PRICE DIFFERENCE — ', 'ABSOLUTE PRICE — ')     # the editable tables (modifier_rule_pricing)
FS_NOTES_BOX = 'NOTES → WONKA'
FS_HEADINGS = ('HOW THE PAPER WAS READ', 'FULL PRICE — ', 'PRICE DIFFERENCE', 'ABSOLUTE PRICE — ',
               'FRIED SPECIALTY — ', 'COLUMN → MODIFIER', 'DISH NAME MAPPING', 'PROPAGATION DETAIL')


def _fs_notes(wb):
    """Notes → Wonka on the Fried Specialty tab: the last column of its price
    tables (one note per dish and size) and the notes box under them
    (instructions or formulas for the whole tab)."""
    if FS_TAB not in wb.sheetnames:
        return []
    ws = wb[FS_TAB]
    rows = [[c.value for c in row] for row in ws.iter_rows()]
    out = []
    i = 0
    while i < len(rows):
        title = _text(rows[i][0]) if rows[i] else ''
        if title.startswith(FS_TABLES) and i + 1 < len(rows):
            hdr = [_text(v) for v in rows[i + 1]]
            col = {h: j for j, h in enumerate(hdr) if h}
            nc = next((j for h, j in col.items() if h.lower().startswith('notes')), None)
            j = i + 2
            # to the next section of the tab (a blank row inside the table is skipped)
            while j < len(rows) and not (rows[j] and _text(rows[j][0]).startswith(FS_HEADINGS + (FS_NOTES_BOX,))):
                r = rows[j]
                if not (r and any(v not in (None, '') for v in r)):
                    j += 1
                    continue
                note = _text(r[nc]) if nc is not None and nc < len(r) else ''
                if note:
                    dish, size = _text(r[col['Dish']]) if 'Dish' in col else '', \
                        _text(r[col['Size']]) if 'Size' in col else ''
                    out.append({'tab': FS_TAB, 'row': j + 1, 'question_id': '', 'category': 'Fried Specialty note',
                                'dish_group': _text(r[col['Dish Group']]) if 'Dish Group' in col else '',
                                'dish': f'{dish} [{size}]' if size else dish, 'current_price': None,
                                'expected_price': None, 'menu_price': None,
                                'details': title.split(' — ')[0].title() + ' table', 'note': note})
                j += 1
            i = j
            continue
        if title.startswith(FS_NOTES_BOX):
            j = i + 1
            # the box ends at the next section heading of the tab
            while j < len(rows) and not (rows[j] and _text(rows[j][0]).startswith(FS_HEADINGS)):
                note = ' '.join(_text(v) for v in rows[j] if _text(v))
                if note:
                    out.append({'tab': FS_TAB, 'row': j + 1, 'question_id': '', 'category': 'Fried Specialty note',
                                'dish_group': '', 'dish': '', 'current_price': None, 'expected_price': None,
                                'menu_price': None, 'details': 'notes box (the whole tab)', 'note': note})
                j += 1
            i = j
            continue
        i += 1
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('report', help='the specialist-edited Price Comparison Report (.xlsx)')
    ap.add_argument('--dir', default='.',
                    help='Part 2 content dir holding part2_summary.json (default: current dir)')
    args = ap.parse_args()

    wb = load_workbook(args.report, rich_text=True)
    unavailable = _unavailable(wb)
    notes, skipped = _notes(wb)
    notes += _fs_notes(wb)
    extra_notes, unread_rows = _extra_columns(wb)
    extra_notes += _rule_notes(wb)
    rules_typed = _rules_typed(wb)
    wb.close()

    path = os.path.join(args.dir, 'part2_summary.json')
    summary = {}
    if os.path.isfile(path):
        try:
            with open(path, encoding='utf-8') as f:
                summary = json.load(f)
        except (OSError, ValueError):
            summary = {}
    summary['specialist_requests'] = {
        'report': args.report,
        'make_unavailable': {'total': len(unavailable), 'dishes': unavailable},
        'notes_for_wonka': {'total': len(notes), 'notes': notes,
                            'skipped_reason': skipped},
        # typed outside the Questionnaire / Fried Specialty notes: other notes
        # columns and columns the specialist added — notes for Wonka too
        'other_notes': {'total': len(extra_notes), 'notes': extra_notes},
        # rows Part 1 did not make (renamed / added): their prices are NOT applied
        'unread_rows': {'total': len(unread_rows), 'rows': unread_rows},
        'rules_tab_typed': {'total': len(rules_typed), 'cells': rules_typed},
    }
    os.makedirs(args.dir, exist_ok=True)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(summary, f, indent=2, default=str)

    print('=' * 60)
    print('  SPECIALIST REQUESTS — for Wonka (from the edited report)')
    print(f'  Make permanently unavailable (strikethrough on the dish name): {len(unavailable)}')
    for u in unavailable:
        extra = f' — only "{u["struck_text"]}" is struck' if u['partial'] else ''
        if u.get('not_live_at_part1'):
            extra += f' — was already not live when the report was made ({u["status_at_part1"]})'
        elif u.get('status_at_part1'):
            extra += f' — live; Part 1 noted: {u["status_at_part1"]}'
        print(f'    - Dish Item row {u["row"]}: {u["dish"]} ({u["dish_group"]}){extra}')
    if skipped:
        print(f'  Notes → Wonka: not read — {skipped}')
    else:
        print(f'  Notes → Wonka (Questionnaire column I, Fried Specialty tab): {len(notes)}')
        for n in notes:
            where = ' · '.join(x for x in (n['question_id'], n['dish'], n['details'] if n.get('tab') else '') if x)
            print(f'    - {n.get("tab", "Questionnaire")} row {n["row"]} [{where}]: "{n["note"]}"')
    if extra_notes:
        print(f'  Other notes (Modifier Summary Notes, Price Rules Notes → Wonka, columns the specialist '
              f'added): {len(extra_notes)}')
        for n in extra_notes:
            where = ' · '.join(x for x in (n['question_id'], n['dish_group'], n['dish']) if x)
            print(f'    - {n["tab"]} row {n["row"]} [{where}] ({n["category"]}): "{n["note"]}"')
    if unread_rows:
        print(f'  !! ROWS PART 1 DID NOT MAKE — their prices are NOT applied (a renamed or added dish / '
              f'modifier): {len(unread_rows)}')
        for u in unread_rows:
            was = f' (the row was "{u["was"]}")' if u.get('was') else ''
            vals = ', '.join(f'{k} {v}' for k, v in u['values'].items())
            print(f'    - {u["tab"]} row {u["row"]}: "{u["name"]}"{was}' + (f' — typed: {vals}' if vals else ''))
        print('    Part 2 finds a dish / modifier by its name as Part 1 listed it. Ask the specialist: a '
              'rename or a new item is done with your own tooling; put prices on the original row.')
    if rules_typed:
        print(f'  !! TYPED ON THE PRICE RULES TAB — NOT applied (the tab is for reference): {len(rules_typed)}')
        for t in rules_typed:
            print(f'    - {RULES_TAB} row {t["row"]} (rule #{t["rule"]}: {t["kind"]} — {t["what"]}) '
                  f'[{t["column"]}]: {t["was"] or "(empty)"} → {t["now"]}')
        print('    To change a rule: edit it on the Modifier Rule tab when its "Where to change it" says so, '
              'otherwise ask the specialist and write it in Notes → Wonka on that row (part2.md 4b).')
    print('  The scripts apply none of these — Wonka carries them out (part2.md §0b).')
    print(f'  Summary JSON: {path}')
    print('=' * 60)
    return 0


if __name__ == '__main__':
    sys.exit(main())
