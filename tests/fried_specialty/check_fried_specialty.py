"""Fried Specialty / Modifier Rule tabs (maintainer, 2026-10-16).

    python3 check_fried_specialty.py <bundle_dir>

Pins: both tabs are built whenever Fried Specialty dishes are priced per dish
on their Select Rice items — also when the paper prints no Fried Specialty
table (scenario A) or only some of the dishes (scenario B); the Fried
Specialty tab shows FULL PRICE (paper; grey = not printed, today's price),
PRICE DIFFERENCE and ABSOLUTE PRICE (the specialist types there — plain
numbers, no + sign), Notes → Wonka; Part 2 applies those cells, refuses what
is not a price, never mixes up a sorted table, reports the same rule edited
differently on both tabs, and hands the notes to Wonka. A restaurant that
prices Select Rice once for every dish (on modifier_item) gets no tables.
Exit 1 if any check fails."""
import json
import os
import shutil
import sys
import tempfile

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '..', 'modifier_rule'))
sys.path.insert(0, os.path.join(HERE, '..', 'edits'))
sys.path.insert(0, os.path.join(HERE, '..', 'lib'))
from build_fixture import make_raw  # noqa: E402
import check_edits as ce  # noqa: E402
from xlformula import cf_kind  # noqa: E402

RESULTS = []
FS = 'Fried Specialty'
TITLES = {'FULL': 'FULL PRICE — ', 'DIFF': 'PRICE DIFFERENCE — ', 'ABS': 'ABSOLUTE PRICE — '}


def check(desc, ok, detail=''):
    RESULTS.append(bool(ok))
    print(f"  {'PASS' if ok else 'FAIL'}  {desc}" + ('' if ok or not detail else f'  -- {detail}'))


def kind(rule):
    d = rule.dxf
    fill = (d.fill.fgColor.rgb or '') + (d.fill.bgColor.rgb or '') if d is not None and d.fill is not None else ''
    font = (d.font.color.rgb or '') if d is not None and d.font is not None and d.font.color is not None else ''
    if 'C00000' in font:
        return 'INVALID'
    if 'FFC000' in fill:
        return 'EDIT'
    return '?'


S = 'Select Rice'


def build(paper):
    """R99937 Side Wok: Fried Specialties priced per dish on Select Rice items —
    four sizes by difference (one on 'Order', not 'Specialty'), two absolute;
    a Honey Sauce add-on and a group-level Select Rice attachment."""
    variants = ['Order', 'Specialty', 'Small', 'Large']
    dishes = [('Chicken Wings', 'Fried Specialties', {'Specialty': 7.99}),
              ('Chicken Fingers', 'Fried Specialties', {'Specialty': 8.50}),
              ('Fried Shrimp', 'Fried Specialties', {'Specialty': 9.50}),
              ('Teriyaki Beef', 'Fried Specialties', {'Order': 8.50}),
              ('Fried Fish', 'Fried Specialties', {'Specialty': 0.00}),
              ('Fried Scallop', 'Fried Specialties', {'Specialty': 0.00}),
              ('Egg Roll Platter', 'Fried Specialties', {'Specialty': 6.00}),
              ('Fried Wonton', 'Fried Specialties', {'Specialty': 5.00}),      # side rules with no price
              ('Lemon Chicken', 'Fried Specialties', {'Small': 7.00, 'Large': 10.00}),   # a rule for every size
              ('Egg Roll', 'Appetizers', {'Order': 1.75})]
    mod_groups = {S: (1, ['No Rice', 'By Itself', 'French Fries', 'Pork Fried Rice', 'Plain Lo Mein', 'White Rice'],
                      ['Fried Specialties']),
                  'Sauce': (0, ['Honey Sauce'], ['Fried Specialties']),
                  'Select Sauce': (0, ['Honey Mustard'], ['Fried Specialties'])}   # an optional add-on
    mod_items = {m: {'Order': 0.0} for m in ('No Rice', 'By Itself', 'French Fries', 'Pork Fried Rice',
                                             'Plain Lo Mein', 'White Rice', 'Honey Mustard')}
    mod_items['Honey Sauce'] = {'Order': 0.50}
    rules = [('Fried Specialties', '', 'Specialty', S, '', None)]           # attaches Select Rice (a gate)
    for dish, var in (('Chicken Wings', 'Specialty'), ('Chicken Fingers', 'Specialty'),
                      ('Fried Shrimp', 'Specialty'), ('Teriyaki Beef', 'Order')):
        rules += [('', dish, var, '', 'French Fries', 1.60), ('', dish, var, '', 'Pork Fried Rice', 2.40)]
    rules += [('', 'Chicken Wings', 'Specialty', '', 'Plain Lo Mein', 2.90),
              ('', 'Fried Fish', 'Specialty', '', 'By Itself', 8.25),
              ('', 'Fried Fish', 'Specialty', '', 'French Fries', 10.95),
              ('', 'Fried Fish', 'Specialty', '', 'Pork Fried Rice', 10.95),
              ('', 'Fried Fish', '', 'Sauce', 'Honey Sauce', 0.50),                # an add-on, not a side
              ('', 'Fried Fish', 'Specialty', '', 'Honey Mustard', 0.75),          # a "Select" add-on, not a side
              ('', 'Fried Scallop', 'Specialty', '', 'No Rice', 0.00),             # an alias before By Itself
              ('', 'Fried Scallop', 'Specialty', '', 'By Itself', 6.95),
              ('', 'Fried Scallop', 'Specialty', '', 'French Fries', 9.95),     # no Pork Fried Rice rule
              ('', 'Fried Wonton', 'Specialty', '', 'French Fries', None),
              ('', 'Lemon Chicken', '', '', 'French Fries', 1.50)]
    make_raw('raw.xlsx', 'R99937', 'Side Wok', variants, dishes, mod_groups, mod_items, rules)
    secs = [{'menu_section': 'Appetizers', 'price_columns': [], 'default_price': None,
             'items': [{'name': 'Egg Roll', 'prices': {'Order': 1.95}}]}]
    if paper:
        cols = ['w. French Fries', 'w. Pork Fried Rice']
        secs.append({'menu_section': 'Fried Specialties', 'price_columns': ['Specialty'], 'default_price': None,
                     'side_pricing': {'columns': cols}, 'items': [
                         {'name': 'Chicken Wings', 'prices': {'Specialty': 7.99},
                          'side_prices': {cols[0]: 9.79, cols[1]: 10.39}},          # fries +1.80 (was 1.60)
                         {'name': 'Chicken Fingers', 'prices': {'Specialty': 8.50},
                          'side_prices': {cols[0]: 10.10, cols[1]: 10.90}},         # unchanged
                         {'name': 'Fried Fish', 'prices': {'Specialty': 8.50},
                          'side_prices': {cols[0]: 11.25, cols[1]: 11.25}}]})       # absolute, all up
    json.dump({'restaurant': {'name': 'Side Wok'}, 'sections': secs}, open('ocr.json', 'w'))


def fs_tables(path='report.xlsx'):
    """{'FULL' / 'DIFF' / 'ABS': {(dish, size): {header: (value, grey font, fill rgb)}}} + rows / headers."""
    ws = load_workbook(path)[FS]
    out, where = {}, {}
    for r in range(1, ws.max_row + 1):
        a = str(ws.cell(r, 1).value or '')
        t = next((k for k, v in TITLES.items() if a.startswith(v)), None)
        if not t:
            continue
        hdr = {str(ws.cell(r + 1, c).value): c for c in range(1, ws.max_column + 1) if ws.cell(r + 1, c).value}
        out[t], where[t] = {}, {}
        rr = r + 2
        while ws.cell(rr, 2).value:
            key = (ws.cell(rr, 2).value, ws.cell(rr, 3).value or '')
            cells = {}
            for h, c in hdr.items():
                cell = ws.cell(rr, c)
                cells[h] = (cell.value, bool(cell.font and cell.font.color is not None and cell.font.italic),
                            cell.fill.fgColor.rgb[-6:] if cell.fill and cell.fill.fill_type else '')
            out[t][key] = cells
            where[t][key] = (rr, hdr)
            rr += 1
    return out, where


def final_rules(path='final_raw.xlsx'):
    ws = load_workbook(path)['modifier_rule']
    return {(r[9] or '', r[10] or '', r[12] or ''): r[2] for r in ws.iter_rows(min_row=4, values_only=True)
            if r and str(r[0] or '').startswith('{')}


def p_fs(path='report.xlsx'):
    return [' '.join(str(c) for c in row if c not in (None, ''))
            for row in load_workbook(path)['Questionnaire'].iter_rows(values_only=True)
            if str(row[0] or '').startswith('P-FS')]


def scenario_a(scripts, work):
    print('\nScenario A — the paper prints no Fried Specialty table')
    d = os.path.join(work, 'a')
    os.makedirs(d)
    os.chdir(d)
    build(paper=False)
    out = ce.part1(scripts, compare=True)
    check('Part 1 runs (compare included)', all(v[0] == 0 for v in out.values()),
          {k: v[1][-300:] for k, v in out.items() if v[0]})
    wb = load_workbook('report.xlsx')
    check('both tabs are built although the paper prints no side table', 'Modifier Rule' in wb.sheetnames
          and FS in wb.sheetnames, wb.sheetnames)
    _c, mrows = ce.mrv(wb['Modifier Rule'])
    mkeys = {(d or '', v or '', m or '') for d, v, m in mrows}
    check('the Modifier Rule tab lists every Fried Specialty rule — a dish on "Order" too, the Honey Sauce add-on',
          ('Teriyaki Beef', 'Order', 'French Fries') in mkeys and ('Fried Fish', '', 'Honey Sauce') in mkeys
          and ('Fried Scallop', 'Specialty', 'By Itself') in mkeys, sorted(mkeys)[:6])
    t, _w = fs_tables()
    check('PRICE DIFFERENCE lists the difference-priced sizes, ABSOLUTE PRICE the absolute ones',
          sorted(t.get('DIFF', {})) == [('Chicken Fingers', 'Specialty'), ('Chicken Wings', 'Specialty'),
                                        ('Fried Shrimp', 'Specialty'), ('Lemon Chicken', ''), ('Teriyaki Beef', 'Order')]
          and sorted(t.get('ABS', {})) == [('Fried Fish', 'Specialty'), ('Fried Scallop', 'Specialty')],
          (sorted(t.get('DIFF', {})), sorted(t.get('ABS', {}))))
    hdr = list(t['DIFF'][('Chicken Wings', 'Specialty')])
    check('one column per Select Rice side the dishes price (not the add-ons, even one in a "Select" group; not '
          'White Rice; not By Itself / No Rice); a size whose side rules have no price is left out (Fried Wonton)',
          [h for h in hdr if h in ('French Fries', 'Pork Fried Rice', 'Plain Lo Mein', 'Honey Sauce', 'Honey Mustard',
                                   'White Rice', 'By Itself', 'No Rice')] == ['French Fries', 'Pork Fried Rice',
                                                                             'Plain Lo Mein']
          and not any(k[0] == 'Fried Wonton' for tb in t.values() for k in tb), hdr)
    full = t['FULL']
    check("FULL PRICE shows today's prices in grey when nothing is printed (Chicken Wings fries 7.99 + 1.60 = "
          "9.59; Fried Fish fries 10.95, Plain 8.25)",
          full[('Chicken Wings', 'Specialty')]['French Fries'][:2] == (9.59, True)
          and full[('Fried Fish', 'Specialty')]['French Fries'][:2] == (10.95, True)
          and full[('Fried Fish', 'Specialty')]['Plain'][:2] == (8.25, True),
          (full[('Chicken Wings', 'Specialty')]['French Fries'], full[('Fried Fish', 'Specialty')]['Plain']))
    ab = t['ABS'][('Fried Scallop', 'Specialty')]
    check('a side the dish has no rule for is a grey, empty cell (Fried Scallop has no Pork Fried Rice rule); '
          'Plain is its By Itself 6.95, not the No Rice $0.00 listed first',
          ab['Pork Fried Rice'][0] is None and ab['Pork Fried Rice'][2] == 'EDEDED'
          and ab['Plain (By Itself)'][0] == 6.95, ab)
    check('a rule for every size of a two-size dish has no single full price (Lemon Chicken: blank, not 10.00 + 1.50)',
          full[('Lemon Chicken', '')]['French Fries'][0] is None
          and t['DIFF'][('Lemon Chicken', '')]['French Fries'][0] == 1.5, full[('Lemon Chicken', '')])
    pfs = p_fs()
    check('the Questionnaire asks about them (P-FS): no Fried Specialty table on the paper, 7 of 7 dish sizes',
          any('7 of 7' in r and 'prints no Fried Specialty table' in r for r in pfs), pfs)
    shutil.copy('report.xlsx', 'edited.xlsx')
    p2 = ce.part2(scripts, with_rules=True)
    mr = p2['summary'].get('modifier_rule', {})
    check('an unedited report writes no modifier_rule cell', p2['apply'][0] == 0
          and mr.get('out_unit_price_cells_written') == 0, (p2['apply'][1][-400:], mr.get('out_unit_price_cells_written')))
    rc, out = ce.run(scripts, 'modifier_rule_pricing.py', 'compare', 'ocr.json', 'raw.xlsx', '--report', 'report.xlsx')
    wb2 = load_workbook('report.xlsx')
    titles = [str(c.value) for c in wb2[FS]['A'] if str(c.value or '').startswith(tuple(TITLES.values()))]
    check('re-running compare rebuilds the tab and the P-FS row, never doubles them',
          rc == 0 and len(titles) == 3 and len(p_fs()) == 2, (rc, titles, p_fs()))

    # a blank row inside a table: the rows below it are still read
    base = os.getcwd()
    for tag, drop_mr in (('blank', False), ('no_mr', True)):
        dd = os.path.join(work, 'a_' + tag)
        shutil.copytree(base, dd)
        os.chdir(dd)
        for f_ in ('final_raw.xlsx', 'part2_summary.json'):
            if os.path.exists(f_):
                os.remove(f_)
        wb = load_workbook('report.xlsx')
        _t, where = fs_tables()
        ws = wb[FS]
        rows_ = sorted(r for r, _h in where['DIFF'].values())
        hdr = where['DIFF'][('Teriyaki Beef', 'Order')][1]
        if not drop_mr:
            for c in range(1, ws.max_column + 1):                   # empty a whole row of the table
                ws.cell(rows_[0], c).value = None
        else:
            del wb['Modifier Rule']
        rr = where['DIFF'][('Teriyaki Beef', 'Order')][0]
        ws.cell(rr, hdr['French Fries']).value = 1.95
        ws.cell(rr, hdr['Notes → Wonka']).value = 'teriyaki fries per the client'
        wb.save('edited.xlsx')
        p2 = ce.part2(scripts, with_rules=True)
        f = final_rules() if os.path.exists('final_raw.xlsx') else {}
        notes = [n.get('note') for n in p2['summary'].get('specialist_requests', {}).get('notes_for_wonka', {})
                 .get('notes', [])]
        if not drop_mr:
            check('a blank row inside a table does not end it: the edit and the note below it are read',
                  f.get(('Teriyaki Beef', 'Order', 'French Fries')) == '$1.95' and 'teriyaki fries per the client' in notes,
                  (f.get(('Teriyaki Beef', 'Order', 'French Fries')), notes))
        else:
            check('a report whose Modifier Rule tab was deleted still applies the Fried Specialty tables',
                  p2['apply'][0] == 0 and f.get(('Teriyaki Beef', 'Order', 'French Fries')) == '$1.95',
                  (p2['apply'][1][-300:], f.get(('Teriyaki Beef', 'Order', 'French Fries'))))
        os.chdir(base)


def scenario_b(scripts, work):
    print('\nScenario B — the paper prints 3 of the 6, and the specialist edits the tables')
    base = os.path.join(work, 'b')
    os.makedirs(base)
    os.chdir(base)
    build(paper=True)
    out = ce.part1(scripts, compare=True)
    check('Part 1 runs', all(v[0] == 0 for v in out.values()), {k: v[1][-300:] for k, v in out.items() if v[0]})
    t, where = fs_tables()
    full, diff, ab = t['FULL'], t['DIFF'], t['ABS']
    check('FULL PRICE: printed prices in black, the rest in grey (Fried Shrimp, Teriyaki Beef, Fried Scallop)',
          full[('Chicken Wings', 'Specialty')]['French Fries'][:2] == (9.79, False)
          and full[('Fried Fish', 'Specialty')]['Plain'][:2] == (8.5, False)
          and full[('Fried Shrimp', 'Specialty')]['French Fries'][:2] == (11.1, True)
          and full[('Teriyaki Beef', 'Order')]['Pork Fried Rice'][:2] == (10.9, True),
          {k: v.get('French Fries') for k, v in full.items()})
    check('PRICE DIFFERENCE / ABSOLUTE PRICE hold what Part 2 would write: Chicken Wings fries 1.80 (blue), '
          'Chicken Fingers fries 1.60 (green), Fried Fish By Itself 8.50 and fries 11.25 (blue)',
          diff[('Chicken Wings', 'Specialty')]['French Fries'][::2] == (1.8, 'ADD8E6')
          and diff[('Chicken Fingers', 'Specialty')]['French Fries'][::2] == (1.6, 'C6EFCE')
          and ab[('Fried Fish', 'Specialty')]['Plain (By Itself)'][::2] == (8.5, 'ADD8E6')
          and ab[('Fried Fish', 'Specialty')]['French Fries'][::2] == (11.25, 'ADD8E6'),
          (diff[('Chicken Wings', 'Specialty')]['French Fries'], ab[('Fried Fish', 'Specialty')]))
    pfs = p_fs()
    check('P-FS lists only the 4 not printed', any('4 of 7' in r and 'Fried Shrimp' in r and 'Teriyaki Beef [Order]' in r
                                                   and 'Fried Scallop' in r and 'Lemon Chicken' in r for r in pfs), pfs)

    # the specialist's edits
    wb = load_workbook('report.xlsx')
    ws = wb[FS]

    def put(tb, dish, size, col, v):
        rr, hdr = where[tb][(dish, size)]
        ws.cell(rr, hdr[col]).value = v
        return ws.cell(rr, hdr[col]).coordinate
    typed = {
        'diff 1.75': put('DIFF', 'Fried Shrimp', 'Specialty', 'French Fries', 1.75),          # an edit, no + sign
        'diff +2.50 text': put('DIFF', 'Teriyaki Beef', 'Order', 'Pork Fried Rice', '+2.50'),  # a + sign is fine too
        'abs 11.5 text': put('ABS', 'Fried Scallop', 'Specialty', 'French Fries', '11.5'),
        'by itself 7.25': put('ABS', 'Fried Scallop', 'Specialty', 'Plain (By Itself)', 7.25),
        'over part 1': put('ABS', 'Fried Fish', 'Specialty', 'Plain (By Itself)', 8.75),     # Part 1 said 8.50
        'letters': put('DIFF', 'Chicken Fingers', 'Specialty', 'Pork Fried Rice', 'abc'),
        '1395': put('DIFF', 'Chicken Fingers', 'Specialty', 'French Fries', 1395),
        'misplaced': put('DIFF', 'Fried Shrimp', 'Specialty', 'Pork Fried Rice', 24.0),       # 10× the live 2.40
        'x': put('ABS', 'Fried Fish', 'Specialty', 'Pork Fried Rice', 'x'),
        'no rule': put('ABS', 'Fried Scallop', 'Specialty', 'Pork Fried Rice', 10.95),
        'plain over': put('DIFF', 'Chicken Wings', 'Specialty', 'Plain (Dish Item price)', 8.49),
        'conflict': put('DIFF', 'Chicken Wings', 'Specialty', 'Plain Lo Mein', 3.10),
    }
    put('DIFF', 'Fried Shrimp', 'Specialty', 'Notes → Wonka', 'client: shrimp + lo mein is 12.95')
    # the Modifier Rule tab: one rule edited differently there, one edited only there
    _c, mrows = ce.mrv(wb['Modifier Rule'])
    mrows = {(d or '', v or '', m or ''): r for (d, v, m), r in mrows.items()}
    wb['Modifier Rule'].cell(mrows[('Chicken Wings', 'Specialty', 'Plain Lo Mein')], 2).value = 3.20
    wb['Modifier Rule'].cell(mrows[('Fried Fish', 'Specialty', 'French Fries')], 2).value = 11.45   # FS untouched (11.25)
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, 1).value or '').startswith('NOTES → WONKA'):
            ws.cell(r + 2, 2).value = 'Every Lo Mein side = Pork Fried Rice side + 0.50'
            break
    wb.save('edited.xlsx')
    wbv = load_workbook('edited.xlsx')
    seen = {k: cf_kind(wbv, wbv[FS], c, kind) for k, c in typed.items()}
    want = {'diff 1.75': 'EDIT', 'diff +2.50 text': 'EDIT', 'abs 11.5 text': 'EDIT', 'by itself 7.25': 'EDIT',
            'over part 1': 'EDIT',
            'letters': 'INVALID', '1395': 'INVALID', 'misplaced': 'INVALID', 'x': 'INVALID', 'no rule': 'INVALID',
            'conflict': 'EDIT', 'plain over': 'INVALID'}
    check('the sheet shows each typed cell the way Part 2 treats it (orange = applied edit, red = refused)',
          seen == want, {k: (seen[k], want[k]) for k in want if seen[k] != want[k]})

    # a quick sort of the PRICE DIFFERENCE block (visible columns only, descending dish name)
    rows_ = sorted(where['DIFF'].values(), key=lambda x: x[0])
    first, last = rows_[0][0], rows_[-1][0]
    hdr = rows_[0][1]
    notes_c = hdr['Notes → Wonka']
    block = [[ws.cell(r, c).value for c in range(1, notes_c + 1)] for r in range(first, last + 1)]
    block.sort(key=lambda row: str(row[1]), reverse=True)
    wb2 = load_workbook('edited.xlsx')
    ws2 = wb2[FS]
    for i, row in enumerate(block):
        for c, v in enumerate(row, 1):
            ws2.cell(first + i, c).value = v
    wb2.save('edited.xlsx')
    # after the sort the colours still belong to each dish (the rules look its hidden values up by key)
    wbs = load_workbook('edited.xlsx')
    wss = wbs[FS]
    at = {wss.cell(r, 2).value: r for r in range(first, last + 1)}
    cols = {'diff 1.75': ('Fried Shrimp', 'French Fries'), 'misplaced': ('Fried Shrimp', 'Pork Fried Rice'),
            'letters': ('Chicken Fingers', 'Pork Fried Rice'), 'conflict': ('Chicken Wings', 'Plain Lo Mein'),
            'untouched Part 1 change': ('Chicken Wings', 'French Fries'), 'untouched': ('Teriyaki Beef', 'French Fries')}
    seen2 = {k: cf_kind(wbs, wss, wss.cell(at[d], hdr[c]).coordinate, kind) for k, (d, c) in cols.items()}
    check('after a quick sort of the table, each cell keeps its own colour (untouched cells none)',
          seen2 == {'diff 1.75': 'EDIT', 'misplaced': 'INVALID', 'letters': 'INVALID', 'conflict': 'EDIT',
                    'untouched Part 1 change': None, 'untouched': None}, seen2)
    rc, out = ce.run(scripts, 'modifier_rule_pricing.py', 'compare', 'ocr.json', 'raw.xlsx', '--report',
                     'edited.xlsx', '-o', 'rerun.xlsx')
    check('compare refuses to rebuild tabs that hold the specialist\'s edits and notes (nothing written)',
          rc == 1 and 'already holds the specialist' in out and not os.path.exists('rerun.xlsx'), out[-300:])

    p2 = ce.part2(scripts, with_rules=True)
    check('Part 2 runs', all(v[0] == 0 for k, v in p2.items() if isinstance(v, tuple) and k != 'tsv'),
          {k: v[1][-300:] for k, v in p2.items() if isinstance(v, tuple) and v[0]})
    f = final_rules()
    want = {('Fried Shrimp', 'Specialty', 'French Fries'): '$1.75',
            ('Teriyaki Beef', 'Order', 'Pork Fried Rice'): '$2.50',
            ('Fried Scallop', 'Specialty', 'French Fries'): '$11.50',
            ('Fried Scallop', 'Specialty', 'By Itself'): '$7.25',
            ('Fried Fish', 'Specialty', 'By Itself'): '$8.75',                     # typed over Part 1's 8.50
            ('Chicken Fingers', 'Specialty', 'Pork Fried Rice'): '$2.40',          # letters — kept
            ('Chicken Fingers', 'Specialty', 'French Fries'): '$1.60',             # 1395 — kept
            ('Fried Shrimp', 'Specialty', 'Pork Fried Rice'): '$2.40',             # misplaced — kept
            ('Fried Fish', 'Specialty', 'Pork Fried Rice'): '$10.95',              # x refused: the rule is held
            ('Chicken Wings', 'Specialty', 'Plain Lo Mein'): '$2.90',              # conflict — not applied
            ('Fried Fish', 'Specialty', 'French Fries'): '$11.45',                 # edited on Modifier Rule only
            ('Chicken Wings', 'Specialty', 'French Fries'): '$1.80'}               # Part 1's paper change
    got = {k: f.get(k) for k in want}
    check('Part 2 writes the table edits (no + sign needed, a + sign fine), keeps every refused cell, and '
          'a sorted table still lands on the right dishes', got == want,
          {k: (got[k], want[k]) for k in want if got[k] != want[k]})
    mr = p2['summary'].get('modifier_rule', {})
    whys = {(x.get('dish'), x.get('modifier')): x.get('why', '') for x in mr.get('ignored_input', [])
            if x.get('tab', '').startswith('Fried Specialty')}
    check('each refusal is reported with its reason (not a price, misplaced decimal, x, no rule, Plain of a '
          'difference-priced dish)',
          'not a valid price' in whys.get(('Chicken Fingers', 'Pork Fried Rice'), '')
          and 'not a valid price' in whys.get(('Chicken Fingers', 'French Fries'), '')
          and 'misplaced decimal' in whys.get(('Fried Shrimp', 'Pork Fried Rice'), '')
          and 'x is not used' in whys.get(('Fried Fish', 'Pork Fried Rice'), '')
          and 'no rule for Pork Fried Rice' in whys.get(('Fried Scallop', 'Pork Fried Rice'), '')
          and 'Dish Item tab' in whys.get(('Chicken Wings', 'Plain'), ''), whys)
    tc = mr.get('tab_conflicts', [])
    check('the rule edited differently on both tabs is reported, not applied',
          len(tc) == 1 and tc[0].get('dish') == 'Chicken Wings' and tc[0].get('modifier_rule_tab') == '$3.20'
          and tc[0].get('fried_specialty_tab') == '$3.10', tc)
    notes = [(n.get('tab'), n.get('dish'), n.get('note'))
             for n in p2['summary'].get('specialist_requests', {}).get('notes_for_wonka', {}).get('notes', [])]
    check('Notes → Wonka on the tab reach Wonka: the row note (with its dish) and the box note',
          ('Fried Specialty', 'Fried Shrimp [Specialty]', 'client: shrimp + lo mein is 12.95') in notes
          and ('Fried Specialty', '', 'Every Lo Mein side = Pork Fried Rice side + 0.50') in notes, notes)
    rep = p2['rep'][1]
    check('part2_report shows the conflict, the refusals and the notes',
          'Modifier Rule / Fried Specialty' in rep and 'has no rule for Pork Fried Rice' in rep
          and 'Every Lo Mein side' in rep, rep[-1500:])


def twin(scripts, work):
    print('\nA dish the paper does not print takes the printed dishes\' same side change (price twin) — said so')
    d = os.path.join(work, 'twin')
    os.makedirs(d)
    os.chdir(d)
    dishes = [('Chicken Wings', 'Fried Specialties', {'Specialty': 7.99}),
              ('Chicken Fingers', 'Fried Specialties', {'Specialty': 8.50}),
              ('Teriyaki Beef', 'Fried Specialties', {'Order': 8.50}),
              ('Egg Roll', 'Appetizers', {'Order': 1.75})]
    mod_groups = {S: (1, ['By Itself', 'French Fries', 'Pork Fried Rice'], ['Fried Specialties'])}
    mod_items = {m: {'Order': 0.0} for m in ('By Itself', 'French Fries', 'Pork Fried Rice')}
    rules = [('Fried Specialties', '', 'Specialty', S, '', None)]
    for dish, var in (('Chicken Wings', 'Specialty'), ('Chicken Fingers', 'Specialty'), ('Teriyaki Beef', 'Order')):
        rules += [('', dish, var, '', 'French Fries', 1.60), ('', dish, var, '', 'Pork Fried Rice', 2.40)]
    make_raw('raw.xlsx', 'R99939', 'Twin Wok', ['Order', 'Specialty'], dishes, mod_groups, mod_items, rules)
    cols = ['w. French Fries', 'w. Pork Fried Rice']
    json.dump({'restaurant': {'name': 'Twin Wok'}, 'sections': [
        {'menu_section': 'Fried Specialties', 'price_columns': ['Specialty'], 'default_price': None,
         'side_pricing': {'columns': cols}, 'items': [
             {'name': 'Chicken Wings', 'prices': {'Specialty': 7.99}, 'side_prices': {cols[0]: 9.79, cols[1]: 10.59}},
             {'name': 'Chicken Fingers', 'prices': {'Specialty': 8.50},
              'side_prices': {cols[0]: 10.30, cols[1]: 11.10}}]}]}, open('ocr.json', 'w'))
    out = ce.part1(scripts, compare=True)
    t, _w = fs_tables()
    tb = t['DIFF'][('Teriyaki Beef', 'Order')]
    pfs = p_fs()
    check('the filled sides of the unprinted dish are purple (not printed), and P-FS names them as filled — '
          'not "today\'s prices"', tb['French Fries'][::2] == (1.8, 'E4DFEC') and tb['Pork Fried Rice'][::2] == (2.6, 'E4DFEC')
          and any('filled from the printed dishes' in r and 'Teriyaki Beef [Order]' in r for r in pfs)
          and 'got side prices from the printed dishes' in out['cmp'][1], (tb, pfs))
    shutil.copy('report.xlsx', 'edited.xlsx')
    ce.part2(scripts, with_rules=True)
    f = final_rules()
    check('… and Part 2 writes them unless the specialist changes them',
          f.get(('Teriyaki Beef', 'Order', 'French Fries')) == '$1.80'
          and f.get(('Teriyaki Beef', 'Order', 'Pork Fried Rice')) == '$2.60', f)


def merged_columns(scripts, work):
    print('\nSides at the same price on every row share one column — typed once, written to each')
    M = ['French Fries', 'Plain Fried Rice', 'Fried Rice', 'Pork Fried Rice']

    def setup(tag, paper):
        d = os.path.join(work, 'merged_' + tag)
        os.makedirs(d)
        os.chdir(d)
        dishes = [('Chicken Wings', 'Fried Specialties', {'Specialty': 7.99}),
                  ('Chicken Fingers', 'Fried Specialties', {'Specialty': 8.50}),
                  ('Teriyaki Beef', 'Fried Specialties', {'Order': 8.50}),
                  ('Egg Roll', 'Appetizers', {'Order': 1.75})]
        mod_groups = {S: (1, ['By Itself'] + M, ['Fried Specialties'])}
        mod_items = {m: {'Order': 0.0} for m in ['By Itself'] + M}
        rules = [('Fried Specialties', '', 'Specialty', S, '', None)]
        for dish, var in (('Chicken Wings', 'Specialty'), ('Chicken Fingers', 'Specialty'), ('Teriyaki Beef', 'Order')):
            rules += [('', dish, var, '', 'French Fries', 1.60), ('', dish, var, '', 'Plain Fried Rice', 2.40),
                      ('', dish, var, '', 'Fried Rice', 2.40),
                      ('', dish, var, '', 'Pork Fried Rice', 2.60 if dish == 'Teriyaki Beef' else 2.40)]
        make_raw('raw.xlsx', 'R99941', 'Merge Wok', ['Order', 'Specialty'], dishes, mod_groups, mod_items, rules)
        secs = [{'menu_section': 'Appetizers', 'price_columns': [], 'default_price': None,
                 'items': [{'name': 'Egg Roll', 'prices': {'Order': 1.95}}]}]
        if paper:
            secs.append({'menu_section': 'Fried Specialties', 'price_columns': ['Specialty'], 'default_price': None,
                         'side_pricing': {'columns': ['w. Plain Fried Rice']}, 'items': [
                             {'name': 'Chicken Wings', 'prices': {'Specialty': 7.99},
                              'side_prices': {'w. Plain Fried Rice': 10.79}}]})          # +2.80 (was 2.40)
        json.dump({'restaurant': {'name': 'Merge Wok'}, 'sections': secs}, open('ocr.json', 'w'))
        return ce.part1(scripts, compare=True)

    out = setup('same', paper=False)
    t, where = fs_tables()
    visible = lambda tb: [h for h in t[tb][('Chicken Wings', 'Specialty')] if not h.startswith('_')
                          and ('Rice' in h or 'Fries' in h)]
    check('Plain Fried Rice and Fried Rice (same price on every row) share one column, on FULL PRICE too; Pork '
          'Fried Rice (2.60 on Teriyaki Beef) and French Fries keep their own', out['cmp'][0] == 0
          and visible('DIFF') == visible('FULL') == ['French Fries', 'Plain Fried Rice / Fried Rice', 'Pork Fried Rice'],
          (visible('DIFF'), visible('FULL')))
    wb = load_workbook('report.xlsx')
    rr, h = where['DIFF'][('Chicken Wings', 'Specialty')]
    wb[FS].cell(rr, h['Plain Fried Rice / Fried Rice']).value = 2.75
    wb.save('edited.xlsx')
    wbv = load_workbook('edited.xlsx')
    check('the typed shared cell shows orange (an applied edit)',
          cf_kind(wbv, wbv[FS], wbv[FS].cell(rr, h['Plain Fried Rice / Fried Rice']).coordinate, kind) == 'EDIT')
    p2 = ce.part2(scripts, with_rules=True)
    f = final_rules()
    want = {('Chicken Wings', 'Specialty', 'Plain Fried Rice'): '$2.75',
            ('Chicken Wings', 'Specialty', 'Fried Rice'): '$2.75',
            ('Chicken Wings', 'Specialty', 'Pork Fried Rice'): '$2.40',
            ('Chicken Fingers', 'Specialty', 'Plain Fried Rice'): '$2.40',
            ('Chicken Fingers', 'Specialty', 'Fried Rice'): '$2.40'}
    got = {k: f.get(k) for k in want}
    check('Part 2 writes the one typed price to both rules of that dish and size, nothing else',
          p2['apply'][0] == 0 and got == want, (p2['apply'][1][-300:], got))

    setup('split', paper=True)
    t, _w = fs_tables()
    hdr = list(t['DIFF'][('Chicken Wings', 'Specialty')])
    check('once only one of them is printed (Plain Fried Rice +2.80 blue; Fried Rice filled from it, purple — to '
          'confirm) they are separate columns again', 'Plain Fried Rice' in hdr and 'Fried Rice' in hdr
          and t['DIFF'][('Chicken Wings', 'Specialty')]['Plain Fried Rice'][::2] == (2.8, 'ADD8E6')
          and t['DIFF'][('Chicken Wings', 'Specialty')]['Fried Rice'][::2] == (2.8, 'E4DFEC'),
          {h: t['DIFF'][('Chicken Wings', 'Specialty')][h] for h in hdr if 'Rice' in h and not h.startswith('_')})


def nothing_lost(scripts, work):
    print('\nNothing typed on the side-price tabs is lost without a word (2026-11-18)')
    d = os.path.join(work, 'lost')
    os.makedirs(d)
    os.chdir(d)
    build(paper=True)
    out = ce.part1(scripts, compare=True)
    check('Part 1 runs', all(v[0] == 0 for v in out.values()), {k: v[1][-300:] for k, v in out.items() if v[0]})
    t, where = fs_tables()
    wb = load_workbook('report.xlsx')
    ws = wb[FS]

    def put(tb, dish, size, col, v):
        rr, hdr = where[tb][(dish, size)]
        ws.cell(rr, hdr[col]).value = v
        return ws.cell(rr, hdr[col]).coordinate
    typed = {
        # FULL PRICE is the paper menu, for reference — the natural place to type by mistake
        'full, difference dish': put('FULL', 'Chicken Wings', 'Specialty', 'French Fries', 12.0),   # Part 1: 1.60 → 1.80
        'full + a real edit': put('FULL', 'Fried Fish', 'Specialty', 'Pork Fried Rice', 12.0),
        'full plain, absolute': put('FULL', 'Fried Fish', 'Specialty', 'Plain', 9.0),              # Part 1: 8.25 → 8.50
    }
    put('ABS', 'Fried Fish', 'Specialty', 'Pork Fried Rice', 11.75)          # the right table: stands
    put('DIFF', 'Chicken Fingers', 'Specialty', 'Pork Fried Rice', None)     # emptied (held 2.40)
    untouched = ws.cell(where['FULL'][('Chicken Fingers', 'Specialty')][0],
                        where['FULL'][('Chicken Fingers', 'Specialty')][1]['French Fries']).coordinate
    _c, mrows = ce.mrv(wb['Modifier Rule'])
    mrows = {(dd or '', v or '', mm or ''): r for (dd, v, mm), r in mrows.items()}
    wb['Modifier Rule'].cell(mrows[('Fried Fish', 'Specialty', 'French Fries')], 2).value = None    # emptied: Part 1 said 11.25
    wb['Modifier Rule'].cell(mrows[('Teriyaki Beef', 'Order', 'French Fries')], 1).value = 'FALSE'  # switched off by hand
    # emptied on one tab, a price typed for the same rule on the other — both ways round
    put('DIFF', 'Fried Shrimp', 'Specialty', 'French Fries', None)
    wb['Modifier Rule'].cell(mrows[('Fried Shrimp', 'Specialty', 'French Fries')], 2).value = 1.95
    wb['Modifier Rule'].cell(mrows[('Fried Shrimp', 'Specialty', 'Pork Fried Rice')], 2).value = None
    put('DIFF', 'Fried Shrimp', 'Specialty', 'Pork Fried Rice', 2.95)
    # FULL PRICE cells that are EMPTY (no rule for that side): untouched they must stay as they are;
    # a 0 typed into one is something typed; a cell emptied by hand says nothing (apply does not report it)
    full_cells = [(k, nm, wb[FS].cell(rr, ci)) for k, (rr, hdr) in sorted(where['FULL'].items())
                  for nm, ci in hdr.items() if nm == 'Plain' or nm in ('French Fries', 'Pork Fried Rice', 'Plain Lo Mein')]
    empty_full = [c.coordinate for _k, _nm, c in full_cells if c.value is None]
    wb0 = load_workbook('report.xlsx')                       # as Part 1 made it — nothing typed yet
    before = {c.coordinate: cf_kind(wb0, wb0[FS], c.coordinate, kind) for _k, _nm, c in full_cells}
    zero_at = wb[FS].cell(where['FULL'][('Teriyaki Beef', 'Order')][0],
                          where['FULL'][('Teriyaki Beef', 'Order')][1]['Plain Lo Mein'])
    gone_at = wb[FS].cell(where['FULL'][('Teriyaki Beef', 'Order')][0],
                          where['FULL'][('Teriyaki Beef', 'Order')][1]['Pork Fried Rice'])
    was_zero, was_gone = zero_at.value, gone_at.value
    zero_at.value, gone_at.value = 0, None
    wb.save('edited.xlsx')
    wbv = load_workbook('edited.xlsx')
    seen = {k: cf_kind(wbv, wbv[FS], c, kind) for k, c in typed.items()}
    check('a price typed into the FULL PRICE table turns red at once (not applied); an untouched cell does not',
          all(v == 'INVALID' for v in seen.values()) and cf_kind(wbv, wbv[FS], untouched, kind) is None,
          (seen, cf_kind(wbv, wbv[FS], untouched, kind)))
    check('no FULL PRICE cell is red before anyone types — the empty ones too (a spreadsheet reads a reference '
          'to an empty cell as 0); a 0 typed into an empty cell is red, a cell emptied by hand is not',
          len(empty_full) >= 5 and all(v is None for v in before.values()) and was_zero is None and was_gone is not None
          and cf_kind(wbv, wbv[FS], zero_at.coordinate, kind) == 'INVALID'
          and cf_kind(wbv, wbv[FS], gone_at.coordinate, kind) is None,
          ({c: v for c, v in before.items() if v}, len(empty_full), was_zero, was_gone,
           cf_kind(wbv, wbv[FS], zero_at.coordinate, kind), cf_kind(wbv, wbv[FS], gone_at.coordinate, kind)))
    p2 = ce.part2(scripts, with_rules=True)
    chk = ce.run(scripts, 'part2_check.py', 'edited.xlsx', 'raw_b.xlsx', 'tsv')
    f = final_rules()
    mr = json.load(open('part2_summary.json'))['modifier_rule']
    ign = {(i['dish'], i['modifier']): i for i in mr['ignored_input']}
    check('Part 2 reports each FULL PRICE cell that was typed over, and holds its rule — Part 1\'s own change is '
          'not written either (Chicken Wings fries stays 1.60, Fried Fish By Itself stays 8.25)',
          p2['apply'][0] == 0 and f[('Chicken Wings', 'Specialty', 'French Fries')] == '$1.60'
          and f[('Fried Fish', 'Specialty', 'By Itself')] == '$8.25'
          and 'FULL PRICE table' in ign[('Chicken Wings', 'French Fries')]['why']
          and 'FULL PRICE' in ign[('Chicken Wings', 'French Fries')]['tab']
          and ('Fried Fish', 'By Itself') in ign,
          (f[('Chicken Wings', 'Specialty', 'French Fries')], f[('Fried Fish', 'Specialty', 'By Itself')], sorted(ign)))
    check('a price typed in the right table stands, whatever was typed in FULL PRICE for the same rule (11.75)',
          f[('Fried Fish', 'Specialty', 'Pork Fried Rice')] == '$11.75' and ('Fried Fish', 'Pork Fried Rice') in ign,
          f[('Fried Fish', 'Specialty', 'Pork Fried Rice')])
    cl = {(c['dish'], c['modifier']): c for c in mr['cleared_cells'] if not c.get('changed_elsewhere')}
    moved = {(c['dish'], c['modifier']): c for c in mr['cleared_cells'] if c.get('changed_elsewhere')}
    check('emptied on one tab, a price typed for the same rule on the other (both ways round): the typed price is '
          'written and the emptied cell\'s line says so — never "nothing changed for it"',
          f[('Fried Shrimp', 'Specialty', 'French Fries')] == '$1.95'
          and f[('Fried Shrimp', 'Specialty', 'Pork Fried Rice')] == '$2.95'
          and {k: (c['live_now'], c['tab'].split(' row')[0]) for k, c in moved.items()}
          == {('Fried Shrimp', 'French Fries'): ('$1.95', FS), ('Fried Shrimp', 'Pork Fried Rice'): ('$2.95', 'Modifier Rule')}
          and p2['apply'][1].count('the price typed for this rule on the other tab was applied') == 2
          and p2['rep'][1].count('the price typed for this rule on the other tab was applied') == 2
          and p2['apply'][1].count('nothing changed for it') == len(cl),
          (f[('Fried Shrimp', 'Specialty', 'French Fries')], f[('Fried Shrimp', 'Specialty', 'Pork Fried Rice')], moved))
    check('an emptied cell on either tab changes nothing and is reported — the Modifier Rule one held Part 1\'s '
          '11.25, which is not written',
          set(cl) == {('Chicken Fingers', 'Pork Fried Rice'), ('Fried Fish', 'French Fries')}
          and cl[('Fried Fish', 'French Fries')]['tab'] == 'Modifier Rule'
          and f[('Fried Fish', 'Specialty', 'French Fries')] == '$10.95'
          and f[('Chicken Fingers', 'Specialty', 'Pork Fried Rice')] == '$2.40',
          (sorted(cl), f[('Fried Fish', 'Specialty', 'French Fries')]))
    check('out_is_enabled changed on the Modifier Rule tab is reported (Part 2 never switches a rule)',
          [(e['dish'], e['modifier'], e['tab'], e['live']) for e in mr['enabled_changes']]
          == [('Teriyaki Beef', 'French Fries', 'FALSE', 'TRUE')], mr['enabled_changes'])
    c = json.load(open('part2_summary.json')).get('check', {})
    check('part2_check.py: every instruction applied or reported with its reason (exit 0)',
          chk[0] == 0 and c.get('silent') == 0 and c.get('unasked') == 0 and c.get('not_applied_reported') == 5,
          (chk[0], {k: v for k, v in c.items() if not isinstance(v, list)}, chk[1][-700:]))
    had = 'check' in json.load(open('part2_summary.json'))
    ce.run(scripts, 'modifier_rule_pricing.py', 'apply', 'edited.xlsx', 'final_raw.xlsx', '-o', 'final_raw.xlsx')
    check('apply run again drops the part2_check.py verdict already on file (it was about the output before)',
          had and 'check' not in json.load(open('part2_summary.json')), had)
    pr = load_workbook('report.xlsx')['Price Rules']
    ph = [x.value for x in pr[4]]
    wc, mc, dc = ph.index('Where to change it'), ph.index('Modifier Item'), ph.index('Dish')
    rows_ = [[x.value for x in row] for row in pr.iter_rows(min_row=5) if row[0].value]
    link = next(row for row in pr.iter_rows(min_row=5) if row[dc].value == 'Chicken Wings'
                and row[mc].value == 'French Fries')[wc]
    check('the Price Rules tab says which rules are edited on the Modifier Rule tab (linked to the row)',
          all(str(r[wc]).startswith('Modifier Rule tab · row') for r in rows_)
          and link.hyperlink.location == f"'Modifier Rule'!B{mrows[('Chicken Wings', 'Specialty', 'French Fries')]}",
          [r[wc] for r in rows_][:4])

    # the Modifier Rule tab deleted: the tables are the only source — and a refused / emptied rule is held all the same
    d3 = os.path.join(work, 'lost_no_mr')
    os.makedirs(d3)
    for f_ in ('raw.xlsx', 'report.xlsx', 'ocr.json'):
        shutil.copy(f_, d3)
    os.chdir(d3)
    t3, where3 = fs_tables()
    wb = load_workbook('report.xlsx')
    del wb['Modifier Rule']

    def put3(tb, dish, size, col, v):
        rr, hdr = where3[tb][(dish, size)]
        wb[FS].cell(rr, hdr[col]).value = v
    put3('FULL', 'Chicken Wings', 'Specialty', 'French Fries', 12.0)     # typed into FULL PRICE (Part 1: 1.60 → 1.80)
    put3('ABS', 'Fried Fish', 'Specialty', 'French Fries', None)         # emptied (Part 1: 10.95 → 11.25)
    wb.save('edited.xlsx')
    p3 = ce.part2(scripts, with_rules=True)
    chk3 = ce.run(scripts, 'part2_check.py', 'edited.xlsx', 'raw_b.xlsx', 'tsv')
    f3 = final_rules()
    check('without the Modifier Rule tab: a price typed into FULL PRICE and an emptied cell still hold their rules '
          "(1.60 and 10.95 stay — Part 1's 1.80 / 11.25 are not written), an untouched cell is applied (11.25); "
          'part2_check.py agrees',
          p3['apply'][0] == 0 and f3[('Chicken Wings', 'Specialty', 'French Fries')] == '$1.60'
          and f3[('Fried Fish', 'Specialty', 'French Fries')] == '$10.95'
          and f3[('Fried Fish', 'Specialty', 'Pork Fried Rice')] == '$11.25' and chk3[0] == 0,
          (f3[('Chicken Wings', 'Specialty', 'French Fries')], f3[('Fried Fish', 'Specialty', 'French Fries')],
           f3[('Fried Fish', 'Specialty', 'Pork Fried Rice')], chk3[0], chk3[1][-400:]))
    os.chdir(d)

    # a row deleted from the Modifier Rule tab; an enabled flag emptied there
    d4 = os.path.join(work, 'lost_mr_row')
    os.makedirs(d4)
    for f_ in ('raw.xlsx', 'report.xlsx', 'ocr.json'):
        shutil.copy(os.path.join(d3, f_), d4)
    os.chdir(d4)
    wb = load_workbook('report.xlsx')
    _c4, mrows4 = ce.mrv(wb['Modifier Rule'])
    mrows4 = {(dd or '', v or '', mm or ''): r for (dd, v, mm), r in mrows4.items()}
    wb['Modifier Rule'].cell(mrows4[('Teriyaki Beef', 'Order', 'French Fries')], 1).value = None      # flag emptied
    wb['Modifier Rule'].delete_rows(mrows4[('Chicken Wings', 'Specialty', 'French Fries')])          # Part 1: 1.60 → 1.80
    wb.save('edited.xlsx')
    p4 = ce.part2(scripts, with_rules=True)
    chk4 = ce.run(scripts, 'part2_check.py', 'edited.xlsx', 'raw_b.xlsx', 'tsv')
    f4 = final_rules()
    mr4 = json.load(open('part2_summary.json'))['modifier_rule']
    gone = [i for i in mr4['ignored_input'] if 'row was deleted from the Modifier Rule tab' in i['why']]
    check("a row deleted from the Modifier Rule tab: Part 1's change the Fried Specialty tab still shows is held "
          "(1.60 stays) and said; an emptied enabled flag is said too; part2_check.py agrees",
          f4[('Chicken Wings', 'Specialty', 'French Fries')] == '$1.60'
          and [(i['dish'], i['modifier']) for i in gone] == [('Chicken Wings', 'French Fries')]
          and [(e['dish'], e['modifier'], e['tab']) for e in mr4['enabled_changes']]
          == [('Teriyaki Beef', 'French Fries', '(emptied)')] and chk4[0] == 0,
          (f4[('Chicken Wings', 'Specialty', 'French Fries')], gone, mr4['enabled_changes'], chk4[1][-400:]))
    s4 = json.load(open('part2_summary.json'))           # nobody says why → the check stops it
    s4['modifier_rule']['ignored_input'] = [i for i in s4['modifier_rule']['ignored_input']
                                            if 'row was deleted' not in i['why']]
    json.dump(s4, open('part2_summary.json', 'w'))
    chk4b = ce.run(scripts, 'part2_check.py', 'edited.xlsx', 'raw_b.xlsx', 'tsv')
    check("the check: the deleted row's Part 1 change with nothing on record → exit 1",
          chk4b[0] == 1 and 'Chicken Wings [Specialty] French Fries' in chk4b[1], chk4b[1][-500:])
    os.chdir(d)

    # sides that share a column: a refused cell holds EVERY side in it
    d2 = os.path.join(work, 'lost_shared')
    os.makedirs(d2)
    os.chdir(d2)
    M = ['French Fries', 'Plain Fried Rice', 'Fried Rice', 'Pork Fried Rice']
    dishes = [('Chicken Wings', 'Fried Specialties', {'Specialty': 7.99}),
              ('Chicken Fingers', 'Fried Specialties', {'Specialty': 8.50}),
              ('Teriyaki Beef', 'Fried Specialties', {'Order': 8.50}),
              ('Egg Roll', 'Appetizers', {'Order': 1.75})]
    rules = [('Fried Specialties', '', 'Specialty', S, '', None)]
    for dish, var in (('Chicken Wings', 'Specialty'), ('Chicken Fingers', 'Specialty'), ('Teriyaki Beef', 'Order')):
        rules += [('', dish, var, '', 'French Fries', 1.60), ('', dish, var, '', 'Plain Fried Rice', 2.40),
                  ('', dish, var, '', 'Fried Rice', 2.40),
                  ('', dish, var, '', 'Pork Fried Rice', 2.60 if dish == 'Teriyaki Beef' else 2.40)]
    make_raw('raw.xlsx', 'R99942', 'Shared Hold Wok', ['Order', 'Specialty'], dishes,
             {S: (1, ['By Itself'] + M, ['Fried Specialties'])}, {x: {'Order': 0.0} for x in ['By Itself'] + M}, rules)
    cols = ['w. Plain Fried Rice', 'w. Fried Rice', 'w. Pork Fried Rice']
    json.dump({'restaurant': {'name': 'Shared Hold Wok'}, 'sections': [
        {'menu_section': 'Appetizers', 'price_columns': [], 'default_price': None,
         'items': [{'name': 'Egg Roll', 'prices': {'Order': 1.95}}]},
        {'menu_section': 'Fried Specialties', 'price_columns': ['Specialty'], 'default_price': None,
         'side_pricing': {'columns': cols}, 'items': [
             {'name': 'Chicken Wings', 'prices': {'Specialty': 7.99}, 'side_prices': dict(zip(cols, [10.79, 10.79, 10.99]))},
             {'name': 'Chicken Fingers', 'prices': {'Specialty': 8.50},
              'side_prices': dict(zip(cols, [11.30, 11.30, 11.50]))}]}]}, open('ocr.json', 'w'))
    ce.part1(scripts, compare=True)
    t, where = fs_tables()
    shared = 'Plain Fried Rice / Fried Rice'
    wb = load_workbook('report.xlsx')
    rr, h = where['DIFF'][('Chicken Wings', 'Specialty')]
    wb[FS].cell(rr, h[shared]).value = 'abc'                     # Part 1 said 2.80 for both sides
    rr2, h2 = where['DIFF'][('Chicken Fingers', 'Specialty')]
    was_cf = wb[FS].cell(rr2, h2['Pork Fried Rice']).value       # Part 1: 2.40 → 3.00
    wb[FS].cell(rr2, h2['Pork Fried Rice']).value = None         # emptied on the Fried Specialty tab
    wb.save('edited.xlsx')
    p2 = ce.part2(scripts, with_rules=True)
    chk = ce.run(scripts, 'part2_check.py', 'edited.xlsx', 'raw_b.xlsx', 'tsv')
    f = final_rules()
    mr2 = json.load(open('part2_summary.json'))['modifier_rule']
    ign = {(i['dish'], i['modifier']) for i in mr2['ignored_input']}
    check('a Fried Specialty cell that held Part 1\'s new price (3.00) and was emptied: the rule is held (2.40 '
          'stays) although the Modifier Rule row still shows 3.00 — reported as emptied',
          was_cf == 3 and f[('Chicken Fingers', 'Specialty', 'Pork Fried Rice')] == '$2.40'
          and [(c['dish'], c['modifier']) for c in mr2['cleared_cells']] == [('Chicken Fingers', 'Pork Fried Rice')],
          (was_cf, f[('Chicken Fingers', 'Specialty', 'Pork Fried Rice')], mr2['cleared_cells']))
    check('a refused cell in a shared column holds every side in it (both stay 2.40 — Part 1\'s 2.80 is not '
          'written), each reported; the untouched dish still gets Part 1\'s price',
          t['DIFF'][('Chicken Wings', 'Specialty')][shared][::2] == (2.8, 'ADD8E6')
          and f[('Chicken Wings', 'Specialty', 'Plain Fried Rice')] == '$2.40'
          and f[('Chicken Wings', 'Specialty', 'Fried Rice')] == '$2.40'
          and {('Chicken Wings', 'Plain Fried Rice'), ('Chicken Wings', 'Fried Rice')} <= ign
          and f[('Chicken Fingers', 'Specialty', 'Fried Rice')] == '$2.80' and chk[0] == 0,
          (f[('Chicken Wings', 'Specialty', 'Plain Fried Rice')], f[('Chicken Wings', 'Specialty', 'Fried Rice')],
           sorted(ign), chk[1][-300:]))


def no_side_columns(scripts, work):
    print('\nA dish priced per dish only on By Itself (its sides priced once, on the items): no table, no false DRIFT')
    d = os.path.join(work, 'noside')
    os.makedirs(d)
    os.chdir(d)
    make_raw('raw.xlsx', 'R99940', 'Plain Wok', ['Order', 'Specialty'],
             [('Fried Fish', 'Fried Specialties', {'Specialty': 0.00}), ('Egg Roll', 'Appetizers', {'Order': 1.75})],
             {S: (1, ['By Itself', 'French Fries'], ['Fried Specialties'])},
             {'By Itself': {'Order': 0.0}, 'French Fries': {'Order': 2.00}},
             [('Fried Specialties', '', 'Specialty', S, '', None), ('', 'Fried Fish', 'Specialty', '', 'By Itself', 8.25)])
    json.dump({'restaurant': {'name': 'Plain Wok'}, 'sections': [
        {'menu_section': 'Appetizers', 'price_columns': [], 'default_price': None,
         'items': [{'name': 'Egg Roll', 'prices': {'Order': 1.95}}]}]}, open('ocr.json', 'w'))
    out = ce.part1(scripts, compare=True)
    wb = load_workbook('report.xlsx')
    check('compare builds the Modifier Rule tab, no Fried Specialty tab, and no DRIFT warning',
          out['cmp'][0] == 0 and 'DRIFT' not in out['cmp'][1] and 'Modifier Rule' in wb.sheetnames
          and FS not in wb.sheetnames, (out['cmp'][1][-300:], wb.sheetnames))


def shared_prices(scripts, work):
    print('\nA restaurant that prices Select Rice once for every dish (Modifier Summary) — unchanged')
    d = os.path.join(work, 'shared')
    os.makedirs(d)
    os.chdir(d)
    dishes = [('Chicken Wings', 'Fried Specialties', {'Small': 7.75, 'Large': 12.95}),
              ('Chicken Finger', 'Fried Specialties', {'Order': 13.00})]
    mod_groups = {S: (1, ['White Rice', 'Pork Fried Rice', 'French Fries'], ['Fried Specialties'])}
    mod_items = {'White Rice': {'Order': 0.0}, 'Pork Fried Rice': {'Order': 1.00}, 'French Fries': {'Order': 2.00}}
    rules = [('Fried Specialties', '', 'Order', S, '', None), ('Fried Specialties', '', '', 'Sauce', 'Sauce', 1.00)]
    make_raw('raw.xlsx', 'R99938', 'Shared Wok', ['Order', 'Small', 'Large'], dishes, mod_groups, mod_items, rules)
    json.dump({'restaurant': {'name': 'Shared Wok'}, 'sections': [
        {'menu_section': 'Fried Specialties', 'price_columns': [], 'default_price': None,
         'items': [{'name': 'Chicken Wings', 'prices': {'Small': 7.95, 'Large': 12.95}}]}]}, open('ocr.json', 'w'))
    out = ce.part1(scripts, compare=True)
    wb = load_workbook('report.xlsx')
    check('no per-dish side prices: compare has nothing to do — no Modifier Rule / Fried Specialty tab, no P-FS',
          out['cmp'][0] == 0 and 'Nothing to do' in out['cmp'][1] and 'Modifier Rule' not in wb.sheetnames
          and FS not in wb.sheetnames and not p_fs(), (out['cmp'][1][-300:], wb.sheetnames))


def main():
    bundle = os.path.abspath(sys.argv[1])
    scripts = os.path.join(bundle, 'menu-change-payload', 'scripts')
    work = tempfile.mkdtemp(prefix='fs_checks_')
    for fn in (scenario_a, scenario_b, twin, merged_columns, nothing_lost, no_side_columns, shared_prices):
        try:
            fn(scripts, work)
        except Exception as e:                         # a crash fails the check, never hides the rest
            import traceback
            traceback.print_exc()
            check(f'{fn.__name__} ran', False, repr(e))
    os.chdir(HERE)
    shutil.rmtree(work, ignore_errors=True)
    print(f'\nfried_specialty: {sum(RESULTS)}/{len(RESULTS)} PASS')
    sys.exit(0 if all(RESULTS) else 1)


if __name__ == '__main__':
    main()
