"""Nothing in the system is left out of the report; nothing in the report is
lost on the way to the draft (2026-11-18).

    python3 check_completeness.py <bundle_dir>

Three things teammates reported, each pinned here on R99940 "Complete Wok":

  1. The report missed dishes / whole dish groups. A dish row that repeats its
     root id (it carries an availability entry — "unavailable all day", or a
     lunch-only time window) was taken for a duplicate and dropped; so was a
     priced dish in no dish group. Now every dish the system lists is there:
     $0.00 is a price, NO value means "not listed" (such a dish is left out, as
     before). Switched-off dishes are grey and asked about (P-OFF), the paper is
     still matched against live dishes first, and nothing is guessed for them;
     a priced dish in no dish group is live and compared like the others.
  2. Other things were missing too: modifier groups attached to a single dish,
     modifiers in no group, the $0.00 ones on Modifier Summary (ordinary rows
     now; a modifier with no value is not listed), and every priced
     modifier_rule / dish_rule row. report_check.py compares the finished
     report with the raw on its own and fails when anything is missing.
  3. Part 2 lost changes without a word: action5 crashed (KeyError 'row') on a
     Modifier Summary price typed in a size the menu does not have; an emptied
     cell, a renamed row, a note in Modifier Summary's Notes column, a price
     typed over a dish's second copy next to something invalid were dropped or
     half-applied silently. part2_check.py compares the report's instructions
     with the patched TSVs on its own and fails when one is unaccounted for.

Exit 1 if any check fails."""
import json
import os
import shutil
import sys
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '..', 'modifier_rule'))
sys.path.insert(0, os.path.join(HERE, '..', 'edits'))
sys.path.insert(0, os.path.join(HERE, '..', 'lib'))
from build_fixture import MR_ROW1, MR_ROW2, MR_ROW3  # noqa: E402
import check_edits as ce  # noqa: E402

RESULTS = []
VARIANTS = ['Order', 'Small', 'Large', 'Lunch', 'Party Tray']
AV = ['day_of_week', 'kind', 'start_time', 'end_time', 'start_date', 'end_date', 'reason']
AV_PATH = ['wprop.entity_mutant.availability_times[]', 'wprop.entity_mutant.availability_times[].availability',
           'wprop.entity_mutant.availability_times[].availability',
           'wprop.entity_mutant.availability_times[].availability',
           'wprop.entity_mutant.availability_times[].date_range',
           'wprop.entity_mutant.availability_times[].date_range', 'wprop.entity_mutant.availability_times[]']
OFF = {'kind': 'unavailable_all_day'}
LUNCH_ONLY = {'kind': 'available_range', 'start_time': '11:00:00.000000', 'end_time': '15:00:00.000000'}
ONE_DAY = {'kind': 'unavailable_all_day', 'start_date': '2026-12-25', 'end_date': '2026-12-25'}


def check(desc, ok, detail=''):
    RESULTS.append(bool(ok))
    print(f"  {'PASS' if ok else 'FAIL'}  {desc}" + ('' if ok or not detail else f'  -- {detail}'))


def m(v):
    return '' if v is None else f'${v:.2f}'


def rid(kind, n):
    return f'{{"prod":{{"stable_wid":"Wid(0,{kind},1,0,{n})"}}}}'


def make_raw(path):
    """A raw laid out like a real wsheet export: root + mutant id columns, an
    availability entry on a row that REPEATS the root id, a dish's own modifier
    group, modifier_rule rows with a pre-modifier, a dish_rule tab."""
    wb = Workbook()
    wb.remove(wb.active)

    def tab(title, r1, r2, r3, data):
        ws = wb.create_sheet(title)
        for r in (r1, r2, r3):
            ws.append(r)
        for r in data:
            ws.append(r)

    tab('restaurant_location', ['id', '', ''], ['', '', ''], ['id', 'r_number', 'address1'],
        [['{"id":1}', 'R99940', '1 Test St']])
    tab('restaurant_enterprise', ['id', '', ''], ['', '', ''], ['id', 'e_number', 'restaurant_enterprise'],
        [['{"id":1}', 'ER99940', 'Complete Wok']])

    # dish → (prices, availability entries, own modifier groups, zh)
    dishes = [
        ('Egg Roll', {'Order': 1.75}, [], ['Select Roll'], '春卷'),
        ('Spring Roll', {'Order': 1.95}, [], [], ''),
        ('Crab Rangoon', {'Order': 5.95}, [OFF], [], ''),               # switched off
        ('Cold Noodle', {}, [], [], ''),                                # no value in any size: not listed
        ('General Tso Chicken', {'Small': 8.95, 'Large': 12.95}, [], [], ''),
        ('Sesame Chicken', {'Small': 8.95, 'Large': 12.95}, [], [], ''),
        ('Orange Chicken', {'Small': 8.95, 'Large': 12.95}, [OFF], [], ''),     # switched off: never inferred
        ('Chicken with Snow Peas', {'Small': 8.95, 'Large': 12.95}, [OFF], [], ''),
        ('Kung Pao Chicken', {'Small': 8.95, 'Large': 12.95}, [ONE_DAY], [], ''),   # closed one day: live
        ('Lunch Chicken with Broccoli', {'Lunch': 7.95}, [LUNCH_ONLY], [], ''),     # lunch hours: live
        ('Lunch Beef with Broccoli', {'Lunch': 8.25}, [LUNCH_ONLY], [], ''),
        ('Pumpkin Soup', {'Order': 4.50}, [OFF], [], ''),
        ('Mooncake', {}, [], [], ''),                                   # no price on its row, its 2nd version has one
        ('Seasonal Tea', {}, [], [], ''),                               # no price; ANOTHER dish of the name has one
        ('Shrimp with Snow Pea Pods', {'Small': 9.95, 'Large': 13.95}, [], [], ''),
        ('Shrimp with Snow Peas', {'Large': 13.95}, [OFF], [], ''),     # a switched-off near-namesake
        ('Beef with Scallops', {'Large': 15.00, 'Party Tray': 75.00}, [], [], ''),   # in two dish groups
        ('Party Platter', {'Party Tray': 130.00}, [], [], ''),          # in no dish group, priced: live
        ('Old Dish', {}, [], [], ''),                                   # no group, no value: not listed
        ('Blue Cheese', {'Order': 0.0}, [], [], ''),                    # $0.00 is a price; in no dish group
        ('House Special', {'Large': 14.00}, [], [], ''),                # the name is used twice (see below)
    ]
    groups = [
        ('Appetizers', ['Egg Roll', 'Spring Roll', 'Crab Rangoon', 'Cold Noodle'], ['Sauce']),
        ('Chicken', ['General Tso Chicken', 'Sesame Chicken', 'Orange Chicken', 'Chicken with Snow Peas',
                     'Kung Pao Chicken', 'House Special'], ['Select Rice', 'Taste']),
        ('Lunch Special', ['Lunch Chicken with Broccoli', 'Lunch Beef with Broccoli'], []),
        ('Seasonal', ['Pumpkin Soup', 'Mooncake', 'Seasonal Tea'], []),
        ('Seafood', ['Shrimp with Snow Pea Pods', 'Shrimp with Snow Peas', 'Beef with Scallops'], []),
        ('Beef', ['Beef with Scallops'], []),
        ('Dessert', [], []),                                            # a dish group without dishes
    ]
    dg = []
    for gi, (g, ds, mgs) in enumerate(groups):
        dg.append([rid(1, gi), rid(2, gi), g, '', '', ''])
        dg += [['', '', g, d, '', ''] for d in ds]
        dg += [['', '', g, '', mg, ''] for mg in mgs]
        if g == 'Dessert':
            dg.append(['', '', g, '', '', 'Appetizers'])        # it only shows another group's dishes
    tab('dish_group', ['id', 'id', 'from', 'comprise', 'comprise', 'expand'], ['', '', '', 'to', 'to', 'to'],
        ['root', 'mutant', 'dish_group', 'dish_item', 'modifier_group', 'dish_group'], dg)

    di_r1 = ['id', 'id', 'from', 'comprise'] + ['object'] * len(AV) + ['object'] + ['variant'] * (2 * len(VARIANTS))
    di_r2 = ['', '', '', 'to'] + AV_PATH + ['root_wprop.name_complex'] + \
        ['wprop.unit_price'] * len(VARIANTS) + ['wprop.unit_code'] * len(VARIANTS)
    di_r3 = ['root', 'mutant', 'dish_item', 'modifier_group'] + AV + ['i18n_names:zh_cn'] + VARIANTS + VARIANTS
    di = []
    for i, (name, prices, avail, mgs, zh) in enumerate(dishes):
        codes = {'Egg Roll': {'Order': 'A1'}, 'General Tso Chicken': {'Small': 'C5', 'Large': 'C5'}}.get(name, {})
        di.append([rid(3, i), rid(4, i), name, ''] + [''] * len(AV) + [zh]
                  + [m(prices.get(v)) for v in VARIANTS] + [codes.get(v, '') for v in VARIANTS])
        for e in avail:                 # the availability entry: the ROOT ID REPEATED, no mutant id
            late = {'Party Tray': 40.00} if name == 'Pumpkin Soup' else {}     # a price on that row is the dish's too
            di.append([rid(3, i), '', name, ''] + [e.get(k, '') for k in AV] + ['']
                      + [m(late.get(v)) for v in VARIANTS] + [''] * len(VARIANTS))
        if name in ('Spring Roll', 'Mooncake'):     # a second version (mutant) of the same dish, with its own price
            di.append([rid(3, i), rid(4, 950 + i), name, ''] + [''] * len(AV) + ['']
                      + [m({'Spring Roll': {'Order': 2.25}, 'Mooncake': {'Order': 3.50}}[name].get(v))
                         for v in VARIANTS] + [''] * len(VARIANTS))
        di += [['', '', name, mg] + [''] * (len(AV) + 1 + 2 * len(VARIANTS)) for mg in mgs]
    # ANOTHER dish with the same name (a different root id): only the first can be reached by name
    di.append([rid(3, 900), rid(4, 900), 'House Special', ''] + [''] * len(AV) + ['']
              + [m({'Large': 19.00}.get(v)) for v in VARIANTS] + [''] * len(VARIANTS))
    di.append([rid(3, 901), rid(4, 901), 'Seasonal Tea', ''] + [''] * len(AV) + ['']
              + [m({'Order': 2.00}.get(v)) for v in VARIANTS] + [''] * len(VARIANTS))
    tab('dish_item', di_r1, di_r2, di_r3, di)

    mod_groups = [
        ('Select Rice', 1, ['White Rice', 'Pork Fried Rice', 'Brown Rice']),
        ('Sauce', 0, ['Duck Sauce', 'Hot Oil']),
        ('Taste', 0, ['Mild', 'Spicy']),                                # all $0.00
        ('Select Roll', 0, ['Extra Roll', 'No Cabbage']),               # attached to ONE dish only
        ('Unused Group', 0, ['Gold Leaf']),                             # attached to nothing
    ]
    mg = []
    for gi, (g, mn, items) in enumerate(mod_groups):
        mg.append([rid(5, gi), rid(6, gi), g, '', str(mn)])
        mg += [['', '', g, it, ''] for it in items]
    tab('modifier_group', ['id', 'id', 'from', 'comprise', 'object'], ['', '', '', 'to', 'wprop'],
        ['root', 'mutant', 'modifier_group', 'modifier_item', 'min_number_of_selections'], mg)

    mods = [('White Rice', {'Small': 0.0, 'Large': 0.0}), ('Pork Fried Rice', {'Small': 1.50, 'Large': 1.50}),
            ('Brown Rice', {}), ('Duck Sauce', {'Order': 0.25}), ('Hot Oil', {'Order': 0.0}),
            ('Mild', {'Order': 0.0}), ('Spicy', {'Order': 0.0}), ('Extra Roll', {'Order': 1.50}),
            ('No Cabbage', {}), ('Gold Leaf', {'Order': 5.00}),
            ('Add Avocado', {'Order': 1.50}),                           # in no modifier group
            ('Chopsticks', {'Order': 0.0}),                             # in no modifier group, $0.00
            ('Dead Item', {})]                                          # no value: not listed
    tab('modifier_item', ['id', 'id', 'from'] + ['variant'] * len(VARIANTS),
        ['', '', ''] + ['wprop.unit_price'] * len(VARIANTS), ['root', 'mutant', 'modifier_item'] + VARIANTS,
        [[rid(7, i), rid(8, i), n] + [m(p.get(v)) for v in VARIANTS] for i, (n, p) in enumerate(mods)])

    def rule(i, enabled, price, grp='', dish='', var='', mgrp='', mod='', premod=''):
        row = [''] * len(MR_ROW3)
        row[0] = rid(9, i)
        row[1], row[2] = enabled, m(price)
        row[8], row[9], row[10], row[11], row[12], row[14] = grp, dish, var, mgrp, mod, premod
        return row
    tab('modifier_rule', MR_ROW1, MR_ROW2, MR_ROW3, [
        rule(0, 'TRUE', 0.25, mod='Duck Sauce', premod='With'),         # every dish: = the modifier's own price
        rule(1, 'TRUE', 1.00, grp='Chicken', mgrp='Sauce', premod='With'),
        rule(2, 'TRUE', 2.00, dish='Egg Roll', var='Order', mod='Extra Roll'),
        rule(3, 'FALSE', 0.75, grp='Appetizers', mod='Hot Oil'),        # disabled, but it carries a price
        rule(4, 'TRUE', None, grp='Chicken', mgrp='Select Rice'),       # a gate: no price — not a price rule
    ])
    DR3 = ['basic', 'out_unit_price', 'out_is_enabled', 'out_start_price', 'start_quantity', 'out_is_open_price',
           'restaurant_group', 'restaurant_location', 'menu_item', 'dish_group', 'dish_item', 'variant']
    dr = [''] * len(DR3)
    dr[0], dr[1], dr[2], dr[3], dr[4], dr[10] = rid(10, 0), '$0.10', 'TRUE', '$0.50', '5', 'Egg Roll'
    tab('dish_rule', ['id'] + ['rule'] * (len(DR3) - 1), [''] * len(DR3), DR3, [dr])
    wb.save(path)


OCR = {'restaurant': {'name': 'Complete Wok'}, 'sections': [
    {'menu_section': 'Appetizers', 'price_columns': [], 'default_price': None, 'items': [
        {'name': 'Egg Roll', 'prices': {'Order': 1.95}},
        {'name': 'Spring Roll', 'prices': {'Order': 1.95}},
        {'name': 'Scallion Pancake', 'prices': {'Order': 6.50}}]},              # not in the system at all
    {'menu_section': 'Chicken', 'price_columns': ['Small', 'Large'], 'default_price': None, 'items': [
        {'name': "General Tso's Chicken", 'prices': {'Small': 9.45, 'Large': 13.45}},
        {'name': 'Chicken w. Snow Peas', 'prices': {'Small': 9.25, 'Large': 13.25}},     # switched off in the system
        {'name': 'Kung Pao Chicken', 'prices': {'Small': 9.45, 'Large': 13.45}}]},
    {'menu_section': 'Seafood', 'price_columns': ['Small', 'Large'], 'default_price': None, 'items': [
        {'name': 'Shrimp with Snow Pea Pods', 'prices': {'Small': 10.45, 'Large': 14.45}},
        {'name': 'Shrimp w. Snow Peas', 'prices': {'Large': 14.95}},            # the unpriced namesake
        {'name': 'Beef with Scallops', 'prices': {'Large': 15.50}}]},
    {'menu_section': 'Lunch Special', 'price_columns': ['Lunch'], 'default_price': None, 'items': [
        {'name': 'Lunch Chicken with Broccoli', 'prices': {'Lunch': 8.25}},
        {'name': 'Chicken w. Snow Peas', 'prices': {'Lunch': 7.25}}]},       # printed twice: never folded into one
    {'menu_section': 'Party Trays', 'price_columns': ['Party Tray'], 'default_price': None, 'items': [
        {'name': 'Party Platter', 'prices': {'Party Tray': 140.00}}]},          # a priced dish in no dish group
]}


def fresh(work, name):
    d = os.path.join(work, name)
    if os.path.isdir(d):
        shutil.rmtree(d)
    os.makedirs(d)
    os.chdir(d)
    make_raw('raw.xlsx')
    json.dump(OCR, open('ocr.json', 'w'))


def part1(scripts):
    out = ce.part1(scripts, compare=True)
    out['chk'] = ce.run(scripts, 'report_check.py', 'raw.xlsx', 'report.xlsx')
    return out


def part2(scripts, with_rules=False):
    """ce.part2, then part2_check on the patched TSVs (like the workflow)."""
    out = ce.part2(scripts, with_rules=with_rules)
    out['chk'] = ce.run(scripts, 'part2_check.py', 'edited.xlsx', 'raw_b.xlsx', 'tsv')
    out['summary'] = json.load(open('part2_summary.json'))
    out['rep'] = ce.run(scripts, 'part2_report.py', '.')
    return out


def fill(c):
    return str(c.fill.fgColor.rgb or '')[-6:].upper() if c.fill is not None and c.fill.fill_type == 'solid' else ''


def dish_rows(ws):
    """[(sheet row, group, dish, status)] in sheet order + column map."""
    hdr = [c.value for c in ws[1]]
    col = {h: i + 1 for i, h in enumerate(hdr) if h}
    st = col.get('_ref_key:status')
    return [(r, ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, st).value if st else None)
            for r in range(2, ws.max_row + 1) if ws.cell(r, 2).value], col


def questionnaire(wb):
    return [[c for c in row] for row in wb['Questionnaire'].iter_rows(min_row=2, values_only=True)
            if any(v is not None for v in row)]


# ── 1 + 2: Part 1 ────────────────────────────────────────────────────────────

def part1_checks(scripts, work):
    print('\nPart 1 — every dish, dish group, modifier and priced rule of the system is in the report')
    fresh(work, 'p1')
    out = part1(scripts)
    check('Part 1 runs; report_check.py says COMPLETE (exit 0)',
          all(v[0] == 0 for v in out.values()) and 'RESULT: COMPLETE' in out['chk'][1],
          {k: v[1][-400:] for k, v in out.items() if v[0]})
    wb = load_workbook('report.xlsx')
    ws = wb['Dish Item']
    rows, col = dish_rows(ws)
    names = [d for _r, _g, d, _s in rows]
    by = {(g, d): (r, s) for r, g, d, s in rows}
    all_dishes = {'Egg Roll', 'Spring Roll', 'Crab Rangoon', 'General Tso Chicken', 'Sesame Chicken',
                  'Orange Chicken', 'Chicken with Snow Peas', 'Kung Pao Chicken', 'Lunch Chicken with Broccoli',
                  'Lunch Beef with Broccoli', 'Pumpkin Soup', 'Mooncake', 'Shrimp with Snow Pea Pods',
                  'Shrimp with Snow Peas', 'Beef with Scallops', 'Party Platter', 'House Special', 'Blue Cheese',
                  'Seasonal Tea'}
    check('every dish the system lists has a row on Dish Item (19 dishes; Beef with Scallops under both its groups)',
          set(names) == all_dishes and names.count('Beef with Scallops') == 2 and len(names) == 20,
          (sorted(all_dishes - set(names)), sorted(set(names) - all_dishes)))
    check('a dish with no value in any size is not listed (the system does not list it) — a $0.00 dish is',
          'Cold Noodle' not in names and 'Old Dish' not in names
          and ws.cell(by[('(not in a dish group)', 'Blue Cheese')][0], col['Order']).value == 0, names)
    lunch = [(d, s) for _r, g, d, s in rows if g == 'Lunch Special']
    check('a dish group whose dishes all carry a lunch-hours entry (root id repeated) is there, live, not grey',
          [d for d, _s in lunch] == ['Lunch Chicken with Broccoli', 'Lunch Beef with Broccoli']
          and all(s == 'limited availability' for _d, s in lunch)
          and fill(ws.cell(by[('Lunch Special', 'Lunch Beef with Broccoli')][0], 2)) != 'E7E6E6', lunch)
    r_cr = by[('Appetizers', 'Crab Rangoon')][0]
    check('a switched-off dish ("unavailable all day") is listed grey, with its prices and why (hidden status + note)',
          by[('Appetizers', 'Crab Rangoon')][1] == 'unavailable' and fill(ws.cell(r_cr, 2)) == 'E7E6E6'
          and ws.cell(r_cr, 2).font.italic and ws.cell(r_cr, col['Order']).value == 5.95
          and 'switched off' in (ws.cell(r_cr, 2).comment.text if ws.cell(r_cr, 2).comment else '')
          and 'different dishes' not in ws.cell(r_cr, 2).comment.text,
          (by[('Appetizers', 'Crab Rangoon')], fill(ws.cell(r_cr, 2))))
    r_ps = by[('Seasonal', 'Pumpkin Soup')][0]
    note_ps = ws.cell(r_ps, 2).comment.text if ws.cell(r_ps, 2).comment else ''
    check("a price on a LATER row of a dish (Pumpkin Soup's Party Tray 40.00, on the row repeating its root id) "
          "is not put in a cell Part 2 would write on the wrong row — the cells show the first row (Order 4.50), "
          'the note names the other',
          names.count('Pumpkin Soup') == 1 and ws.cell(r_ps, col['Order']).value == 4.5
          and ws.cell(r_ps, col['Party Tray']).value in (None, '')
          and 'a later row of this dish carries its own prices (Party Tray $40.00)' in note_ps,
          (ws.cell(r_ps, col['Order']).value, ws.cell(r_ps, col['Party Tray']).value, note_ps))
    r_mc = by[('Seasonal', 'Mooncake')][0]
    note_mc = ws.cell(r_mc, 2).comment.text if ws.cell(r_mc, 2).comment else ''
    check('no price on the row Part 2 writes, but its second version has one (Mooncake 3.50): listed grey, empty '
          'cells, the note names the other price',
          by[('Seasonal', 'Mooncake')][1] == 'no price' and fill(ws.cell(r_mc, 2)) == 'E7E6E6'
          and all(ws.cell(r_mc, col[v]).value in (None, '') for v in VARIANTS)
          and '(the others: Order $3.50)' in note_mc, (by[('Seasonal', 'Mooncake')], note_mc))
    r_st = by[('Seasonal', 'Seasonal Tea')][0]
    note_st = ws.cell(r_st, 2).comment.text if ws.cell(r_st, 2).comment else ''
    check('no price on its row, but ANOTHER dish of that name has one (Order 2.00): listed grey, the note says so',
          by[('Seasonal', 'Seasonal Tea')][1] == 'no price' and fill(ws.cell(r_st, 2)) == 'E7E6E6'
          and '2 different dishes carry this name' in note_st and '$2.00' in note_st,
          (by[('Seasonal', 'Seasonal Tea')], note_st))
    check('a dish closed on one date only stays live (not grey)',
          by[('Chicken', 'Kung Pao Chicken')][1] == 'limited availability'
          and fill(ws.cell(by[('Chicken', 'Kung Pao Chicken')][0], 2)) != 'E7E6E6', by[('Chicken', 'Kung Pao Chicken')])
    seasonal = [(d, s) for _r, g, d, s in rows if g == 'Seasonal']
    check('a dish group with no live dish at all is still shown (grey rows)',
          sorted(seasonal) == [('Mooncake', 'no price'), ('Pumpkin Soup', 'unavailable'), ('Seasonal Tea', 'no price')],
          seasonal)
    loose = [(d, s) for _r, g, d, s in rows if g == '(not in a dish group)']
    r_pp = by[('(not in a dish group)', 'Party Platter')][0]
    check("a priced dish in no dish group is listed last, under '(not in a dish group)', LIVE (not grey) and "
          "compared with the paper like any other (Party Platter 140.00, blue)",
          sorted(loose) == [('Blue Cheese', None), ('Party Platter', None)]
          and rows[-1][1] == '(not in a dish group)' and fill(ws.cell(r_pp, 2)) != 'E7E6E6'
          and ws.cell(r_pp, col['Party Tray']).value == 140 and fill(ws.cell(r_pp, col['Party Tray'])) == 'ADD8E6',
          (loose, ws.cell(r_pp, col['Party Tray']).value))
    chicken = [d for _r, g, d, _s in rows if g == 'Chicken']
    check('in a dish group the live dishes come first (reverse-alphabetical, as before), then the ones not live',
          chicken == ['Sesame Chicken', 'Kung Pao Chicken', 'House Special', 'General Tso Chicken',
                      'Orange Chicken', 'Chicken with Snow Peas'], chicken)
    sr = by[('Appetizers', 'Spring Roll')]
    check('a dish with two versions (one root id, two mutants): one row, the first version\'s price, and a note',
          names.count('Spring Roll') == 1 and ws.cell(sr[0], col['Order']).value == 1.95
          and sr[1] == 'several versions' and '2 versions' in ws.cell(sr[0], 2).comment.text
          and '(the others: Order $2.25)' in ws.cell(sr[0], 2).comment.text, (sr, ws.cell(sr[0], 2).comment.text))
    hs = by[('Chicken', 'House Special')]
    check('a name used by two different dishes: the first is shown (14.00), and the row says so',
          ws.cell(hs[0], col['Large']).value == 14 and hs[1] == 'name used by several dishes'
          and '19.00' in ws.cell(hs[0], 2).comment.text, (hs, ws.cell(hs[0], col['Large']).value))

    # the paper against live dishes first
    r_sp = by[('Seafood', 'Shrimp with Snow Pea Pods')][0]
    r_np = by[('Seafood', 'Shrimp with Snow Peas')][0]
    check('a paper item that fits a live dish goes to it (blue), never to a namesake that is not live',
          ws.cell(r_sp, col['Large']).value == 14.45 and fill(ws.cell(r_sp, col['Large'])) == 'ADD8E6'
          and ws.cell(r_np, col['Large']).value == 13.95 and fill(ws.cell(r_np, col['Large'])) == '',
          (ws.cell(r_sp, col['Large']).value, ws.cell(r_np, col['Large']).value))
    r_off = by[('Chicken', 'Chicken with Snow Peas')][0]
    r_ns = by[('Seafood', 'Shrimp with Snow Peas')][0]
    check('a paper item that fits no live dish but one that is NOT live: nothing is guessed onto the grey row '
          '(its system prices stay, no colour), the paper item keeps its P1 row',
          ws.cell(r_off, col['Small']).value == 8.95 and fill(ws.cell(r_off, col['Small'])) == ''
          and ws.cell(r_ns, col['Large']).value == 13.95 and fill(ws.cell(r_off, 2)) == 'E7E6E6',
          (ws.cell(r_off, col['Small']).value, ws.cell(r_ns, col['Large']).value))
    q = questionnaire(wb)
    ids = [str(r[0]) for r in q]
    p1rows = {str(r[3]): r for r in q if str(r[0]).startswith('P1-') and r[0] != 'P1-TRAY'}
    poff = {str(r[3]): r for r in q if str(r[0]).startswith('P-OFF-') and r[0] != 'P-OFF-0'}
    check('Questionnaire P-OFF names each not-live dish a printed name fits, the printed item, its P1 row and what '
          'to do for EVERY reason it is not live; the P1 row says the system has that dish',
          set(poff) == {'Chicken with Snow Peas', 'Shrimp with Snow Peas'}
          and 'make available' in str(poff['Chicken with Snow Peas'][7])
          and "'Chicken w. Snow Peas' (Chicken, Small 9.25, Large 13.25) — not matched — its row is P1-2"
              in str(poff['Chicken with Snow Peas'][7])
          and "'Chicken w. Snow Peas' (Lunch Special, Lunch 7.25) — not matched — its row is P1-4"
              in str(poff['Chicken with Snow Peas'][7])
          and 'make available' in str(poff['Shrimp with Snow Peas'][7])
          and 'Nothing was written on its grey row' in str(poff['Shrimp with Snow Peas'][7])
          and "a dish 'Chicken with Snow Peas' that is NOT live" in str(p1rows['Chicken w. Snow Peas'][7])
          and "a dish 'Shrimp with Snow Peas' that is NOT live" in str(p1rows['Shrimp w. Snow Peas'][7]),
          (sorted(poff), {k: str(v[7])[:160] for k, v in poff.items()}))
    p1 = [str(r[3]) for r in q if str(r[0]).startswith('P1-') and r[0] != 'P1-TRAY']
    check('every printed item that matched no live dish keeps its own P1 row, as before (also the ones a not-live '
          'name fits — printed twice = two rows)',
          p1 == ['Scallion Pancake', 'Chicken w. Snow Peas', 'Shrimp w. Snow Peas', 'Chicken w. Snow Peas'], p1)
    p0 = next((r for r in q if r[0] == 'P-OFF-0'), None)
    check('P-OFF-0 names the other dishes that are not live, and the dish group without dishes',
          p0 is not None and all(n in str(p0[7]) for n in ('Crab Rangoon', 'Orange Chicken', 'Pumpkin Soup',
                                                            'Mooncake', 'Seasonal Tea', 'Dessert (it lists no dish '
                                                            'of its own; it shows the dish group(s) Appetizers)'))
          and '5 more' in str(p0[7])
          and not any(n in str(p0[7]) for n in ('Party Platter', 'Blue Cheese', 'Cold Noodle', 'Old Dish')), p0)
    psize = [r for r in q if str(r[0]).startswith('P-SIZE') and 'Snow Peas' in str(r[3])]
    check('nothing printed is attached to a not-live dish behind the scenes (no P-SIZE row for it)', psize == [],
          psize)
    r_or = by[('Chicken', 'Orange Chicken')][0]
    r_se = by[('Chicken', 'Sesame Chicken')][0]
    check('inference: live Sesame Chicken follows General Tso (purple 9.45); switched-off Orange Chicken is never '
          'guessed (stays 8.95, grey)',
          ws.cell(r_se, col['Small']).value == 9.45 and fill(ws.cell(r_se, col['Small'])) == 'E4DFEC'
          and ws.cell(r_or, col['Small']).value == 8.95 and fill(ws.cell(r_or, col['Small'])) == '',
          (ws.cell(r_se, col['Small']).value, ws.cell(r_or, col['Small']).value))
    summ = {str(r[0]): r[1] for r in wb['Summary'].iter_rows(values_only=True) if r[0]}
    check('the match rate leaves the dishes that are not live out (9 of the 13 live rows matched — not 10 of 20)',
          str(summ.get('Match rate', '')).startswith('9 / 13'), summ.get('Match rate'))

    # modifiers
    ms = wb['Modifier Summary']
    mh = [c.value for c in ms[1]]
    mrows = [(r, ms.cell(r, 1).value, ms.cell(r, 2).value) for r in range(2, ms.max_row + 1)]
    listed = [(g, n) for r, g, n in mrows if n]
    check('Modifier Summary lists the priced modifiers first — also a group attached to one dish only, a group '
          'attached to nothing, and a modifier in no group',
          listed[:5] == [('Select Rice', 'Pork Fried Rice'), ('Sauce', 'Duck Sauce'), ('Select Roll', 'Extra Roll'),
                         ('Unused Group', 'Gold Leaf'), ('(not in a modifier group)', 'Add Avocado')], listed)
    check('then every $0.00 one (a whole $0.00 group, a free item, one in no group) as ORDINARY rows — nothing '
          'hidden, no fold, no label row; a modifier with no value in any size is not listed',
          listed[5:] == [('Select Rice', 'White Rice'), ('Sauce', 'Hot Oil'), ('Taste', 'Mild'), ('Taste', 'Spicy'),
                         ('(not in a modifier group)', 'Chopsticks')]
          and not any(ms.row_dimensions[r].hidden or ms.row_dimensions[r].outlineLevel for r, _g, _n in mrows)
          and all(n for _r, g, n in mrows if g)
          and not any(n in ('Brown Rice', 'No Cabbage', 'Dead Item') for _g, n in listed), listed[5:])
    md_ = wb['Modifier']
    mdh = [c.value for c in md_[1]]
    md_names = {md_.cell(r, mdh.index('Modifier Name:Primary') + 1).value for r in range(2, md_.max_row + 1)}
    check("the report's raw 'Modifier' tab (the system data behind Modifier Summary) has the $0.00 ones and not the "
          'ones with no value',
          {'Hot Oil', 'Mild', 'Chopsticks', 'White Rice'} <= md_names
          and not md_names & {'Brown Rice', 'No Cabbage', 'Dead Item'}, sorted(n for n in md_names if n))
    rc = mh.index('Price rules') + 1
    rules_col = {n: ms.cell(r, rc).value for r, _g, n in mrows if n and ms.cell(r, rc).value}
    check("Modifier Summary's 'Price rules' column points at the rules that stand over a modifier's own price",
          set(rules_col) == {'Duck Sauce', 'Hot Oil', 'Extra Roll'} and str(rules_col['Duck Sauce']).startswith('2 rules')
          and ms.cell(next(r for r, _g, n in mrows if n == 'Extra Roll'), rc).hyperlink is not None, rules_col)
    pr = wb['Price Rules']
    prow = [[c for c in row] for row in pr.iter_rows(min_row=5, values_only=True) if row[0]]
    check('the Price Rules tab lists every rule row that carries a price — a disabled one and the dish_rule too, '
          'not the gate without a price',
          [(r[1], r[2], r[3], r[10] or r[9] or r[7]) for r in prow] == [
              ('modifier rule', 'TRUE', 0.25, 'Duck Sauce'), ('modifier rule', 'TRUE', 1, 'Sauce'),
              ('modifier rule', 'TRUE', 2, 'Extra Roll'), ('modifier rule', 'FALSE', 0.75, 'Hot Oil'),
              ('dish rule', 'TRUE', 0.1, 'Egg Roll')]
          and prow[0][13] == '0.25' and prow[2][13] == '1.50', [(r[1], r[2], r[3], r[10], r[13]) for r in prow])
    s2 = str(wb['Summary']['A2'].value or '')
    check('the Summary says so under its title, with the SYSTEM CHECK block at the bottom',
          s2.startswith('System check: every dish (19)') and 'INCOMPLETE' not in s2
          and any(str(r[0] or '').startswith('RESULT: COMPLETE') for r in wb['Summary'].iter_rows(values_only=True)),
          s2)
    check('tab order: … Dish Code, Price Rules, then the hidden Modifier tab',
          wb.sheetnames[-3:] == ['Dish Code', 'Price Rules', 'Modifier'], wb.sheetnames)

    print('\nreport_check.py fails when something of the system is not in the report')

    def broken(fn, tag):
        shutil.copy('report.xlsx', f'broken_{tag}.xlsx')
        w = load_workbook(f'broken_{tag}.xlsx')
        fn(w)
        w.save(f'broken_{tag}.xlsx')
        return ce.run(scripts, 'report_check.py', 'raw.xlsx', f'broken_{tag}.xlsx', '--no-write')

    def drop_dish(w):
        s = w['Dish Item']
        s.delete_rows(next(r for r in range(2, s.max_row + 1) if s.cell(r, 2).value == 'Crab Rangoon'))
    rc_, o = broken(drop_dish, 'dish')
    check('a dish row removed → exit 1, the dish is named', rc_ == 1 and "dish 'Crab Rangoon' is not on Dish Item" in o,
          o[-300:])

    def drop_mod(w):
        s = w['Modifier Summary']
        s.delete_rows(next(r for r in range(2, s.max_row + 1) if s.cell(r, 2).value == 'Add Avocado'))
    rc_, o = broken(drop_mod, 'mod')
    check('a modifier row removed → exit 1', rc_ == 1 and "modifier 'Add Avocado' is not on Modifier Summary" in o,
          o[-300:])

    def wrong_price(w):
        s = w['Dish Item']
        h = [c.value for c in s[1]]
        s.cell(next(r for r in range(2, s.max_row + 1) if s.cell(r, 2).value == 'Spring Roll'),
               h.index('_ref_sys_Order') + 1).value = 9.99
    rc_, o = broken(wrong_price, 'price')
    check('a system price that is not the raw price → exit 1',
          rc_ == 1 and "price of 'Spring Roll' [Order] — system 1.95, report 9.99" in o, o[-300:])

    def drop_rule(w):
        w['Price Rules'].delete_rows(7)
    rc_, o = broken(drop_rule, 'rule')
    check('a priced rule row removed → exit 1', rc_ == 1 and 'modifier rule row 6' in o, o[-300:])

    def second_group(w):
        s = w['Dish Item']
        h = [c.value for c in s[1]]
        r = next(r for r in range(2, s.max_row + 1) if s.cell(r, 2).value == 'Beef with Scallops'
                 and s.cell(r, 1).value == 'Beef')
        s.delete_rows(r)
    rc_, o = broken(second_group, 'listing')
    check("a dish's second listing removed → exit 1 (its dish group has no row)",
          rc_ == 1 and "dish group 'Beef' has no row" in o, o[-300:])
    def status_of(dish, value):
        def fn(w):
            s = w['Dish Item']
            h = [c.value for c in s[1]]
            for r in range(2, s.max_row + 1):
                if s.cell(r, 2).value == dish:
                    s.cell(r, h.index('_ref_key:status') + 1).value = value
        return fn
    rc_, o = broken(status_of('Egg Roll', 'no price'), 'greyed')
    check('a live dish the report lists as not live → exit 1 (kept out of the comparison = as good as missing)',
          rc_ == 1 and "dish 'Egg Roll' is live in the system but the report lists it as not live" in o, o[-400:])
    rc_, o = broken(status_of('Crab Rangoon', None), 'ungreyed')
    check('a switched-off dish the report lists as live → exit 1',
          rc_ == 1 and "dish 'Crab Rangoon' is not live in the system (switched off) but the report lists it as "
                       "live" in o, o[-400:])
    def blank_shown(w):
        s = w['Dish Item']
        h = [c.value for c in s[1]]
        r = next(r for r in range(2, s.max_row + 1) if s.cell(r, 2).value == 'Spring Roll')
        s.cell(r, h.index('Order') + 1).value = None          # the sheet no longer shows the price …
        s.row_dimensions[r].hidden = True                     # … and the row is hidden
        w['Price Rules'].cell(5, [c.value for c in w['Price Rules'][4]].index('Price') + 1).value = 9.99
    rc_, o = broken(blank_shown, 'shown')
    check('what the sheet SHOWS must be what its hidden copy says: a blanked price, a hidden row, a rule price '
          'that is not the system\'s → exit 1, each named',
          rc_ == 1 and "'Spring Roll' [Order]: the sheet shows ''" in o and "Dish Item row" in o and 'is hidden' in o
          and 'tab shows price 9.99' in o, o[-700:])
    shutil.copy('raw.xlsx', 'raw_empty.xlsx')
    w = load_workbook('raw_empty.xlsx')
    w['dish_item'].delete_rows(4, w['dish_item'].max_row)
    w.save('raw_empty.xlsx')
    rc_, o = ce.run(scripts, 'report_check.py', 'raw_empty.xlsx', 'report.xlsx', '--no-write')
    check('a raw in which no dish can be found → exit 2 "CANNOT CHECK" (never "complete: 0 of 0")',
          rc_ == 2 and 'CANNOT CHECK' in o and 'COMPLETE' not in o.replace('CANNOT', ''), (rc_, o[-300:]))
    rc_, o = ce.run(scripts, 'report_check.py', 'no_such_raw.xlsx', 'report.xlsx', '--no-write')
    rc2, o2 = ce.run(scripts, 'report_check.py', 'ocr.json', 'report.xlsx', '--no-write')
    check('a wrong path or a file that is not a workbook → exit 2 "CANNOT CHECK" (not a verdict on the report)',
          rc_ == 2 and 'CANNOT CHECK' in o and rc2 == 2 and 'CANNOT CHECK' in o2 and 'Traceback' not in o + o2,
          (rc_, o[-200:], rc2, o2[-200:]))
    def fold_mod(w):                                    # a row folded away (as the $0.00 block once was)
        s = w['Modifier Summary']
        r = next(r for r in range(2, s.max_row + 1) if s.cell(r, 2).value == 'Hot Oil')
        s.row_dimensions[r].outlineLevel = 1
        s.row_dimensions[r].hidden = True
    rc_, o = broken(fold_mod, 'fold')
    check('a Modifier Summary row folded away (hidden in an outline) → exit 1 — a row nobody sees counts as '
          'missing', rc_ == 1 and "Modifier Summary row" in o and "('Hot Oil') is hidden" in o, o[-400:])
    shutil.copy('raw.xlsx', 'raw_unpriced.xlsx')       # the system dropped Egg Roll's price after Part 1
    w = load_workbook('raw_unpriced.xlsx')
    di_ = w['dish_item']
    h3_ = [c.value for c in di_[3]]
    for r in range(4, di_.max_row + 1):
        if di_.cell(r, 3).value == 'Egg Roll':
            for v in VARIANTS:
                di_.cell(r, h3_.index(v) + 1).value = None
    w.save('raw_unpriced.xlsx')
    rc_, o = ce.run(scripts, 'report_check.py', 'raw_unpriced.xlsx', 'report.xlsx', '--no-write')
    check('a dish with no value in the system is not expected — when the report lists it anyway, a note says so '
          '(not a failure: nothing is missing)',
          rc_ == 0 and 'Note: 1 item(s) with no value in any size' in o and 'Egg Roll' in o, (rc_, o[-500:]))
    rc_, o = ce.run(scripts, 'report_check.py', 'raw.xlsx', 'report.xlsx', '--no-write')
    check('the untouched report still passes (and has no note about unlisted items)',
          rc_ == 0 and 'anyway' not in o, o[-300:])

    shutil.copy('report.xlsx', 'rerun.xlsx')            # something was written under the block, then the check runs again
    w = load_workbook('rerun.xlsx')
    s = w['Summary']
    s.cell(row=s.max_row + 2, column=1, value='A LATER BLOCK')
    w.save('rerun.xlsx')
    rc_, o = ce.run(scripts, 'report_check.py', 'raw.xlsx', 'rerun.xlsx')
    col_a = [str(r[0] or '') for r in load_workbook('rerun.xlsx')['Summary'].iter_rows(values_only=True)]
    check('running the check again replaces its own block only (one block; what was written under it stays)',
          rc_ == 0 and sum(v.startswith('SYSTEM CHECK') for v in col_a) == 1 and 'A LATER BLOCK' in col_a
          and sum(v.startswith('RESULT: COMPLETE') for v in col_a) == 1, col_a[-12:])


def closed_every_day(scripts, work):
    print('\nA dish closed on each of the seven days is switched off — action1 and the check agree')
    fresh(work, 'p1b')
    wb = load_workbook('raw.xlsx')
    ws = wb['dish_item']
    h3 = [c.value for c in ws[3]]
    r0 = next(r for r in range(4, ws.max_row + 1) if ws.cell(r, 3).value == 'Kung Pao Chicken' and ws.cell(r, 2).value)
    root = ws.cell(r0, 1).value
    for day in ('monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'):
        row = [''] * len(h3)                    # an availability entry: the root id repeated, one per day
        row[0], row[2] = root, 'Kung Pao Chicken'
        row[h3.index('day_of_week')] = day      # (one written in capitals — the same kind)
        row[h3.index('kind')] = 'UNAVAILABLE_ALL_DAY' if day == 'sunday' else 'unavailable_all_day'
        ws.append(row)
    # the Lunch Special dish group switched off (an entry on the group, root id repeated): its two dishes are
    # live by themselves (lunch hours only)
    g = wb['dish_group']
    gr = next(r for r in range(4, g.max_row + 1) if g.cell(r, 3).value == 'Lunch Special' and g.cell(r, 2).value)
    for i, (k, pth) in enumerate(zip(AV, AV_PATH)):
        g.cell(1, g.max_column + 1).value = 'object'
        g.cell(2, g.max_column).value = pth
        g.cell(3, g.max_column).value = k
    gcols = {k: g.max_column - len(AV) + 1 + i for i, k in enumerate(AV)}
    g.insert_rows(gr + 1)
    g.cell(gr + 1, 1).value, g.cell(gr + 1, 3).value = g.cell(gr, 1).value, 'Lunch Special'
    g.cell(gr + 1, gcols['kind']).value = 'unavailable_all_day'
    r1 = next(r for r in range(4, ws.max_row + 1) if ws.cell(r, 3).value == 'Sesame Chicken' and ws.cell(r, 2).value)
    for day in ('monday', 'tuesday'):           # closed two days a week only: still live
        row = [''] * len(h3)
        row[0], row[2] = ws.cell(r1, 1).value, 'Sesame Chicken'
        row[h3.index('day_of_week')], row[h3.index('kind')] = day, 'unavailable_all_day'
        ws.append(row)
    wb.save('raw.xlsx')
    out = part1(scripts)
    ws = load_workbook('report.xlsx')['Dish Item']
    rows, col = dish_rows(ws)
    st = {d: s for _r, _g, d, s in rows}
    check('closed all seven days → listed grey (unavailable); closed two days → live; a dish group switched off '
          '→ its dishes grey; report_check.py agrees on each (exit 0, no false alarm)',
          out['chk'][0] == 0 and 'unavailable' in (st['Kung Pao Chicken'] or '')
          and 'unavailable' not in (st['Sesame Chicken'] or '')
          and 'unavailable' in (st['Lunch Chicken with Broccoli'] or '')
          and 'unavailable' in (st['Lunch Beef with Broccoli'] or ''),
          (out['chk'][0], st['Kung Pao Chicken'], st['Sesame Chicken'], st['Lunch Chicken with Broccoli'],
           out['chk'][1][-400:]))


def no_group_no_family(scripts, work):
    print('\nDishes in no dish group are compared like live ones, but they are no family: nothing is inferred '
          'among them')
    fresh(work, 'p1c')
    wb = load_workbook('raw.xlsx')
    ws = wb['dish_item']
    h3 = [c.value for c in ws[3]]
    for i, n in enumerate(('Extra Rice', 'Fortune Cookies', 'Egg Drop Cup')):      # unrelated, same old price
        row = [''] * len(h3)
        row[0], row[1], row[2] = rid(3, 700 + i), rid(4, 700 + i), n
        row[h3.index('Order')] = '$1.00'
        ws.append(row)
    wb.save('raw.xlsx')
    ocr = json.load(open('ocr.json'))
    ocr['sections'].append({'menu_section': 'Extras', 'price_columns': [], 'default_price': None, 'items': [
        {'name': 'Extra Rice', 'prices': {'Order': 1.10}}, {'name': 'Egg Drop Cup', 'prices': {'Order': 1.10}}]})
    json.dump(ocr, open('ocr.json', 'w'))
    out = part1(scripts)
    ws = load_workbook('report.xlsx')['Dish Item']
    rows, col = dish_rows(ws)
    at = {d: r for r, g, d, _s in rows if g == '(not in a dish group)'}
    recs = [r for r in json.load(open('price_inference_summary.json'))['records']
            if r.get('group') == '(not in a dish group)']
    check("two printed at 1.10 (blue); the unprinted one at the same old price is NOT guessed from them "
          "(Fortune Cookies stays 1.00, no purple) — '(not in a dish group)' is a label, not a dish group",
          all(v[0] == 0 for v in out.values())
          and ws.cell(at['Extra Rice'], col['Order']).value == 1.1
          and fill(ws.cell(at['Extra Rice'], col['Order'])) == 'ADD8E6'
          and ws.cell(at['Fortune Cookies'], col['Order']).value == 1
          and fill(ws.cell(at['Fortune Cookies'], col['Order'])) == '' and recs == [],
          (ws.cell(at['Fortune Cookies'], col['Order']).value, fill(ws.cell(at['Fortune Cookies'], col['Order'])),
           recs[:2], {k: v[1][-200:] for k, v in out.items() if v[0]}))


def priced_elsewhere(scripts, work):
    print('\nPriced only on another row of the name — still listed; a printed name the system has without a price')
    fresh(work, 'p1d')
    wb = load_workbook('raw.xlsx')
    ws = wb['dish_item']
    h3 = [c.value for c in ws[3]]
    oc = h3.index('Order')

    def drow(root, mut, name, price=None):
        row = [''] * len(h3)
        row[0], row[1], row[2] = rid(3, root), (rid(4, mut) if mut is not None else ''), name
        if price is not None:
            row[oc] = f'${price:.2f}'
        ws.append(row)
    drow(710, 710, 'Winter Melon Soup')             # the first dish of the name: no price
    drow(711, 711, 'Winter Melon Soup')             # ANOTHER dish of the name: no price on its first row …
    drow(711, 712, 'Winter Melon Soup', 6.50)       # … its later row (another version) has one
    mi = wb['modifier_item']
    mh = [c.value for c in mi[3]]
    for root, name, price in ((720, 'Dup Mod', None), (721, 'Dup Mod', 1.00),          # named twice: the first
                              (722, 'Dup Sauce', None), (723, 'Dup Sauce', 0.50)):   # row has no value
        row = [''] * len(mh)
        row[0], row[1], row[2] = rid(7, root), rid(8, root), name
        if price is not None:
            row[mh.index('Order')] = f'${price:.2f}'
        mi.append(row)
    wb['modifier_group'].append(['', '', 'Unused Group', 'Dup Sauce', ''])       # Dup Sauce is in a group
    wb.save('raw.xlsx')
    ocr = json.load(open('ocr.json'))
    ocr['sections'][0]['items'].append({'name': 'Cold Noodle', 'prices': {'Order': 5.95}})   # no value in the system
    json.dump(ocr, open('ocr.json', 'w'))
    out = part1(scripts)
    wb = load_workbook('report.xlsx')
    ws = wb['Dish Item']
    rows, col = dish_rows(ws)
    wm = [(r, g, s) for r, g, d, s in rows if d == 'Winter Melon Soup']
    note = ws.cell(wm[0][0], 2).comment.text if wm and ws.cell(wm[0][0], 2).comment else ''
    check("a name whose only price is on a LATER row of its second dish is listed (grey 'no price', the note names "
          "6.50) — action1 and report_check agree (exit 0)",
          len(wm) == 1 and wm[0][2] == 'no price' and fill(ws.cell(wm[0][0], 2)) == 'E7E6E6' and '$6.50' in note
          and out['chk'][0] == 0 and 'anyway' not in out['chk'][1], (wm, note, out['chk'][1][-600:]))
    ms = wb['Modifier Summary']
    dup = {ms.cell(r, 2).value: ms.cell(r, 1).value for r in range(2, ms.max_row + 1)
           if ms.cell(r, 2).value in ('Dup Mod', 'Dup Sauce')}
    check('a modifier whose first row has no value but a namesake has one is listed (cells = its first row: empty), '
          'never dropped — in no group and in a group',
          dup == {'Dup Mod': '(not in a modifier group)', 'Dup Sauce': 'Unused Group'}, dup)
    p1 = {str(r[3]): str(r[7]) for r in questionnaire(wb) if str(r[0]).startswith('P1-') and r[0] != 'P1-TRAY'}
    check("a printed dish the system has with NO value in any size: its P1 row says it is not a new dish — the "
          "price goes in Notes → Wonka (never 'add it' as a second dish of that name)",
          "The system has a dish 'Cold Noodle' with no price in any size" in p1.get('Cold Noodle', '')
          and 'not a new dish' in p1.get('Cold Noodle', '')
          and 'with no price in any size' not in p1.get('Scallion Pancake', ''), p1)


# ── 3: Part 2 ────────────────────────────────────────────────────────────────

def part2_unedited(scripts, work):
    print('\nPart 2 — the unedited report: every Part 1 change lands, on the right row')
    fresh(work, 'p2a')
    part1(scripts)
    shutil.copy('report.xlsx', 'edited.xlsx')
    p2 = part2(scripts, with_rules=False)
    check('Part 2 runs and part2_check.py says OK (exit 0)',
          all(p2[k][0] == 0 for k in ('a4', 'a5', 'tsv', 'chk')) and 'RESULT: OK' in p2['chk'][1],
          {k: p2[k][1][-300:] for k in ('a4', 'a5', 'tsv', 'chk') if p2[k][0]})
    fw = load_workbook('final_raw.xlsx')['dish_item']
    rows = [[c.value for c in row] for row in fw.iter_rows(min_row=4)]
    h = [c.value for c in fw[3]]
    snow = [r for r in rows if r[2] == 'Chicken with Snow Peas' and str(r[0] or '').startswith('{')]
    check('a not-live dish a printed name fits gets nothing from Part 1 (8.95 stays)',
          len(snow) == 2 and snow[0][h.index('Small')] == '$8.95', [r[h.index('Small')] for r in snow])
    twin = [r for r in rows if r[2] == 'House Special' and str(r[0] or '').startswith('{')]
    tw = p2['summary']['action5']['twin_rows_skipped']
    tea = [r for r in rows if r[2] == 'Seasonal Tea' and str(r[0] or '').startswith('{')]
    check('the second dish named House Special / Seasonal Tea (another root id) is never written (19.00 / 2.00 '
          'stay), and noted as a twin',
          [t.get('name') for t in tw if not t.get('kind')] == ['House Special', 'Seasonal Tea']
          and len(twin) == 2 and twin[1][h.index('Large')] == '$19.00'
          and len(tea) == 2 and tea[1][h.index('Order')] == '$2.00' and tea[0][h.index('Order')] in (None, ''),
          (tw, [r[h.index('Large')] for r in twin], [r[h.index('Order')] for r in tea]))
    check("a dish's second VERSION with its own price (Spring Roll 2.25) and a later row carrying a price (Pumpkin "
          "Soup's Party Tray) are never written — and each is said, never silent",
          {(t['name'], t.get('kind'), tuple(t.get('sizes', ()))) for t in tw if t.get('kind')}
          == {('Spring Roll', 'version', ('Order',)), ('Pumpkin Soup', 'later row', ('Party Tray',)),
              ('Mooncake', 'version', ('Order',))}
          and 'second VERSION of the dish' in p2['a5'][1] and 'second VERSION of the dish' in p2['rep'][1], tw)
    pp = [r for r in rows if r[2] == 'Party Platter' and str(r[0] or '').startswith('{')]
    check("a priced dish in no dish group gets Part 1's change like any live dish (Party Platter 130.00 → 140.00)",
          len(pp) == 1 and pp[0][h.index('Party Tray')] == '$140.00', [r[h.index('Party Tray')] for r in pp])
    c = p2['summary']['check']
    check('the check counted every instruction: all applied, none unexplained, nothing unasked',
          c['silent'] == 0 and c['unasked'] == 0 and c['not_applied_reported'] == 0
          and c['applied'] == len(p2['tsv_diff']) and c['applied'] >= 10, (c, len(p2['tsv_diff'])))

    # a verdict is about one output: running action5 again (same dir) must not leave the old verdict on file
    had = 'check' in json.load(open('part2_summary.json'))
    ce.run(scripts, 'action5_to_raw_gsheet.py', 'final_review.xlsx', 'raw_b.xlsx', '-o', 'final_raw.xlsx')
    gone = 'check' not in json.load(open('part2_summary.json'))
    rep = ce.run(scripts, 'part2_report.py', '.')[1]
    check("a new action5 run drops the previous part2_check.py verdict — part2_report says the check has not run "
          "(never yesterday's OK)", had and gone and 'part2_check.py has not run' in rep
          and 'CHECK (part2_check.py)' not in rep, (had, gone, rep[-400:]))


def part2_edits(scripts, work):
    print('\nPart 2 — awkward edits: nothing is lost without a word')
    fresh(work, 'p2b')
    part1(scripts)
    wb = load_workbook('report.xlsx')
    ws = wb['Dish Item']
    rows, col = dish_rows(ws)
    at = {(g, d): r for r, g, d, _s in rows}
    ws.cell(at[('Seasonal', 'Mooncake')], col['Order']).value = 6.25                  # first price on its own row
    ws.cell(at[('Chicken', 'Chicken with Snow Peas')], col['Small']).value = 9.25      # typed on a switched-off dish
    ws.cell(at[('Appetizers', 'Egg Roll')], col['Order']).value = None                 # emptied (held 1.95, Part 1's price)
    ws.cell(at[('Beef', 'Beef with Scallops')], col['Large']).value = 'abc'            # not a price on ONE copy
    ws.cell(at[('Chicken', 'Kung Pao Chicken')], 2).value = 'Kung Pao Chicken Deluxe'  # renamed
    ws.cell(at[('Chicken', 'Kung Pao Chicken')], col['Small']).value = 9.95
    ws.cell(at[('Appetizers', 'Crab Rangoon')], 2).font = Font(strike=True)            # struck: already switched off
    ws.cell(at[('Lunch Special', 'Lunch Beef with Broccoli')], 2).font = Font(strike=True)   # struck: live (lunch hours)
    ws.cell(at[('Chicken', 'House Special')], 2).font = Font(strike=True)              # struck: live (a shared name)
    ws.cell(at[('Seasonal', 'Seasonal Tea')], 2).font = Font(strike=True)              # struck: not live (no price)
    extra = ws.max_column + 1
    ws.cell(1, extra).value = 'My notes'
    ws.cell(at[('Seafood', 'Shrimp with Snow Pea Pods')], extra).value = 'ask about the jumbo size'
    ms = wb['Modifier Summary']
    mh = [c.value for c in ms[1]]
    mat = {ms.cell(r, 2).value: r for r in range(2, ms.max_row + 1) if ms.cell(r, 2).value}
    ms.cell(mat['Duck Sauce'], mh.index('Order') + 1).value = 0.35                     # a rule also prices it
    ms.cell(mat['Extra Roll'], mh.index('Party Tray') + 1).value = 3.0                 # fine: a new price
    ms.cell(mat['Gold Leaf'], mh.index('13 Ounce') + 1).value = 2.0                    # a size the menu does not have
    ms.cell(mat['Pork Fried Rice'], mh.index('Small') + 1).value = None                # emptied
    ms.cell(mat['Add Avocado'], mh.index('Notes') + 1).value = 'only on rolls'         # a note
    ms.cell(mat['Hot Oil'], mh.index('Order') + 1).value = 0.5                         # a $0.00 item gets a price
    ms.cell(mat['Spicy'], 2).value = 'Extra Spicy'                                     # a renamed modifier row …
    ms.cell(mat['Spicy'], mh.index('Order') + 1).value = 0.75                          # … with a price typed on it
    pr = wb['Price Rules']
    ph = [c.value for c in pr[4]]
    pr.cell(5, ph.index('Notes → Wonka (write an instruction)') + 1).value = 'make it 0.35 too'
    md = wb['Modifier']                                 # the raw data tab behind Modifier Summary — the wrong place
    dh = [c.value for c in md[1]]
    r_er = next(r for r in range(2, md.max_row + 1) if md.cell(r, dh.index('Modifier Name:Primary') + 1).value == 'Extra Roll')
    md.cell(r_er, dh.index('Order') + 1).value = 1.75                                  # was 1.50
    wb.save('edited.xlsx')
    p2 = part2(scripts, with_rules=False)
    a5 = p2['summary']['action5']
    req = p2['summary']['specialist_requests']
    check("a Modifier Summary price in a size the live menu does not have: action5 finishes (it used to crash with "
          "KeyError 'row'), the cell is reported",
          p2['a5'][0] == 0 and 'Traceback' not in p2['a5'][1]
          and any(c.get('name') == 'Gold Leaf' and c.get('variant') == '13 Ounce' and c.get('value') == '2.00'
                  for c in a5['ignored_input']['cells']), (p2['a5'][0], a5['ignored_input']['cells']))
    mi = ce.live('final_raw.xlsx', 'modifier_item')
    di = ce.live('final_raw.xlsx', 'dish_item')
    fw = load_workbook('final_raw.xlsx')['dish_item']
    h3 = [c.value for c in fw[3]]
    snow = [[c.value for c in row] for row in fw.iter_rows(min_row=4)
            if row[2].value == 'Chicken with Snow Peas' and str(row[0].value or '').startswith('{')]
    check("a price typed on a switched-off dish's grey row goes to its priced row; its availability row is not "
          'touched, and is not called a twin',
          len(snow) == 2 and snow[0][h3.index('Small')] == '$9.25' and snow[1][h3.index('Small')] in (None, '')
          and not any(t.get('name') == 'Chicken with Snow Peas' for t in a5['twin_rows_skipped']),
          ([r[h3.index('Small')] for r in snow], a5['twin_rows_skipped']))
    check("a price typed on a grey 'no price' row lands on the dish's own row (its other version keeps 3.50); a "
          'price typed on a $0.00 modifier is written',
          di['Mooncake'][0]['Order'] == '$6.25' and di['Mooncake'][1]['Order'] == '$3.50'
          and mi['Hot Oil'][0]['Order'] == '$0.50'
          and mi['Extra Roll'][0]['Party Tray'] == '$3.00', (di['Mooncake'], mi['Hot Oil'][0]))
    dt = [c for c in a5['ignored_input']['cells'] if c.get('tab') == 'Modifier']
    check("a price typed on the raw 'Modifier' tab (not on Modifier Summary) is not applied — and says so, with "
          'where to type it instead',
          mi['Extra Roll'][0]['Order'] == '$1.50' and len(dt) == 1 and dt[0]['name'] == 'Extra Roll'
          and dt[0]['variant'] == 'Order' and dt[0]['value'] == '1.75' and 'Modifier Summary tab' in dt[0]['why']
          and "changed on the 'Modifier' tab" in p2['rep'][1] and "changed on the 'Modifier' tab" in p2['a5'][1],
          (mi['Extra Roll'][0], dt))
    cl = {(c['tab'], c['name'], c['variant']): c for c in a5['cleared_cells']['cells']}
    check('an emptied cell changes nothing and is reported — the Dish Item one held Part 1\'s new price, said so',
          set(cl) == {('Dish Item', 'Egg Roll', 'Order'), ('Modifier Summary', 'Pork Fried Rice', 'Small')}
          and cl[('Dish Item', 'Egg Roll', 'Order')]['part1_change'] and di['Egg Roll'][0]['Order'] == '$1.75'
          and mi['Pork Fried Rice'][0]['Small'] == '$1.50', sorted(cl))
    check('a dish under two groups: something that is not a price on one copy holds the size — the other '
          "copy's Part 1 price (15.50) is NOT written",
          di['Beef with Scallops'][0]['Large'] == '$15.00'
          and any(c.get('name') == 'Beef with Scallops' and c.get('value') == 'abc' for c in a5['ignored_input']['cells']),
          di['Beef with Scallops'][0])
    fu = {f['item']: f for f in a5['rule_followups']['items']}
    ds = fu.get('Duck Sauce', {}).get('rules', [])
    ho = fu.get('Hot Oil', {}).get('rules', [])
    check('a changed modifier that an enabled price rule also prices: each rule is listed — the one that names the '
          'item (it still says the old price) AND the one for its whole modifier group; a disabled rule (Hot Oil '
          '0.75) is not asked about',
          sorted(fu) == ['Duck Sauce', 'Hot Oil'] and fu['Duck Sauce']['new'] == '$0.35'
          and [(x['row'], x['price'], x['premod'], x['modifier_group'], x['same_as_old']) for x in ds]
          == [(4, '$0.25', 'With', '', True), (5, '$1.00', 'With', 'Sauce', False)]
          and [(x['row'], x['price'], x['modifier_group']) for x in ho] == [(5, '$1.00', 'Sauce')]
          and mi['Duck Sauce'][0]['Order'] == '$0.35'
          and 'a rule for the whole group Sauce' in p2['rep'][1] and 'a rule for the whole group Sauce' in p2['a5'][1],
          fu)
    un = req['unread_rows']['rows']
    check('a renamed dish row and a renamed modifier row are reported as rows Part 1 did not make (their prices '
          'are not applied)',
          [(u['tab'], u['name'], u['was']) for u in un] == [('Dish Item', 'Kung Pao Chicken Deluxe', 'Kung Pao Chicken'),
                                                            ('Modifier Summary', 'Extra Spicy', 'Spicy')]
          and un[0]['values'].get('Small') == '9.95' and di['Kung Pao Chicken'][0]['Small'] == '$8.95'
          and mi['Spicy'][0]['Order'] == '$0.00'
          and any(c.get('name') == 'Extra Spicy' and 'not one the report listed' in c.get('why', '')
                  for c in a5['ignored_input']['cells']), un)
    notes = {(n['tab'], n['dish']): n for n in req['other_notes']['notes']}
    check("a note in Modifier Summary's Notes column, in a column the specialist added, and on the Price Rules tab "
          'all reach Wonka',
          notes[('Modifier Summary', 'Add Avocado')]['note'] == 'only on rolls'
          and notes[('Dish Item', 'Shrimp with Snow Pea Pods')]['note'] == 'ask about the jumbo size'
          and "column 'My notes'" in notes[('Dish Item', 'Shrimp with Snow Pea Pods')]['category']
          and any(n['tab'] == 'Price Rules' and n['note'] == 'make it 0.35 too' and 'Duck Sauce' in n['details']
                  for n in req['other_notes']['notes']), sorted(notes))
    mu = {m['dish']: m for m in req['make_unavailable']['dishes']}
    said = {d: next((ln for ln in p2['req'][1].splitlines() if f': {d} (' in ln), '') for d in mu}
    check('a struck dish that was already switched off says so — and only that one: a live dish with a note '
          '(lunch hours only, a name used twice) is never called "already not live"',
          sorted(mu) == ['Crab Rangoon', 'House Special', 'Lunch Beef with Broccoli', 'Seasonal Tea']
          and mu['Crab Rangoon']['status_at_part1'] == 'unavailable' and mu['Crab Rangoon']['not_live_at_part1'] is True
          and 'was already not live' in said['Crab Rangoon']
          and mu['Seasonal Tea']['status_at_part1'] == 'no price' and mu['Seasonal Tea']['not_live_at_part1'] is True
          and mu['Lunch Beef with Broccoli']['not_live_at_part1'] is False
          and mu['House Special']['not_live_at_part1'] is False
          and all('already not live' not in said[d] and 'live; Part 1 noted' in said[d]
                  for d in ('Lunch Beef with Broccoli', 'House Special')), (mu, said))
    c = p2['summary']['check']
    check('part2_check.py: every instruction is applied or reported with its reason (exit 0)',
          p2['chk'][0] == 0 and c['silent'] == 0 and c['unasked'] == 0 and c['not_applied_reported'] >= 5, c)
    rep = p2['rep'][1]
    check('part2_report prints it all: rows Part 1 did not make, emptied cells, the price rule, the check line',
          all(t in rep for t in ('ROWS PART 1 DID NOT MAKE', 'Kung Pao Chicken Deluxe', 'Emptied cells',
                                 'Price rules that still price a modifier changed here', 'Duck Sauce',
                                 'CHECK (part2_check.py)', '0 NOT ACCOUNTED FOR', 'only on rolls')), rep[-900:])

    print('\npart2_check.py fails when a change is unaccounted for')

    def tamper(tag, fn):
        d = f'../p2b_{tag}'
        if os.path.isdir(d):
            shutil.rmtree(d)
        shutil.copytree('.', d)
        here = os.getcwd()
        os.chdir(d)
        fn()
        out = ce.run(scripts, 'part2_check.py', 'edited.xlsx', 'raw_b.xlsx', 'tsv')
        os.chdir(here)
        return out

    def set_tsv(tab, name, variant, value):
        p = os.path.join('tsv', f'{tab}.tsv')
        rows = [ln.split('\t') for ln in open(p, encoding='utf-8').read().split('\n')]
        ci = rows[2].index(variant)
        r = next(r for r in rows[3:] if len(r) > 2 and r[2] == name and r[0].startswith('{'))
        r[ci] = value
        open(p, 'w', encoding='utf-8').write('\n'.join('\t'.join(r) for r in rows))

    rc_, o = tamper('revert', lambda: set_tsv('dish_item', 'Spring Roll', 'Order', '$1.95')
                    or set_tsv('dish_item', 'General Tso Chicken', 'Small', '$8.95'))
    check('an applied change missing from the TSV → exit 1, named',
          rc_ == 1 and 'General Tso Chicken [Small]' in o and 'nothing says why' in o, o[-500:])
    rc_, o = tamper('unasked', lambda: set_tsv('modifier_item', 'Gold Leaf', 'Order', '$9.99'))
    check('a price changed that the report did not ask for → exit 1',
          rc_ == 1 and 'Gold Leaf [Order] changed $5.00 → $9.99' in o, o[-500:])

    def hide_reason():
        s = json.load(open('part2_summary.json'))
        s['action5']['ignored_input'] = {'total': 0, 'cells': []}
        json.dump(s, open('part2_summary.json', 'w'))
    rc_, o = tamper('unreported', hide_reason)
    check("a change that was not applied and has no reason on record → exit 1 (also the cell changed on the raw "
          "'Modifier' tab)",
          rc_ == 1 and 'Beef with Scallops [Large]' in o and 'Modifier tab: Extra Roll [Order]' in o, o[-700:])

    def hide_cleared():
        s = json.load(open('part2_summary.json'))
        s['action5']['cleared_cells'] = {'total': 0, 'cells': []}
        json.dump(s, open('part2_summary.json', 'w'))
    rc_, o = tamper('cleared', hide_cleared)
    check('an emptied cell that nobody reported → exit 1', rc_ == 1 and 'Egg Roll [Order]' in o, o[-500:])


def part2_two_copies(scripts, work):
    print('\nPart 2 — a dish under two groups: one rule for a refused or emptied copy')
    fresh(work, 'p2c')
    part1(scripts)
    wb = load_workbook('report.xlsx')
    ws = wb['Dish Item']
    rows, col = dish_rows(ws)
    at = {(g, d): r for r, g, d, _s in rows}
    ws.cell(at[('Seafood', 'Beef with Scallops')], col['Large']).value = None          # emptied on one copy
    ws.cell(at[('Beef', 'Beef with Scallops')], col['Party Tray']).value = '12,5'       # invalid on one copy …
    ws.cell(at[('Seafood', 'Beef with Scallops')], col['Party Tray']).value = 80        # … a real edit on the other
    wb.save('edited.xlsx')
    p2 = part2(scripts, with_rules=False)
    di = ce.live('final_raw.xlsx', 'dish_item')
    check("emptied on one copy: the size is held (the other copy's Part 1 price 15.50 is not written), reported",
          di['Beef with Scallops'][0]['Large'] == '$15.00'
          and any(c['name'] == 'Beef with Scallops' and c['variant'] == 'Large'
                  for c in p2['summary']['action5']['cleared_cells']['cells']), di['Beef with Scallops'][0])
    check('not a price on one copy, a real edit on the other: the edit is written (80.00), the bad cell reported',
          di['Beef with Scallops'][0]['Party Tray'] == '$80.00'
          and any(c['name'] == 'Beef with Scallops' and c['value'] == '12,5'
                  for c in p2['summary']['action5']['ignored_input']['cells']), di['Beef with Scallops'][0])
    check('part2_check.py agrees (exit 0)', p2['chk'][0] == 0 and p2['summary']['check']['silent'] == 0,
          p2['chk'][1][-400:])
    held = next(c for c in p2['summary']['action5']['cleared_cells']['cells']
                if c['name'] == 'Beef with Scallops' and c['variant'] == 'Large')
    check("the emptied cell's line names the dish's other row, held with it (one dish, one price)",
          [o['group'] for o in held.get('other_rows', [])] == ['Beef'] and not held.get('changed_by_other_row')
          and 'live stays $15.00' in p2['rep'][1] and '(Beef) is held with it (one dish, one price)' in p2['rep'][1]
          and '(Beef) is held with it (one dish, one price)' in p2['a5'][1], held)

    # emptied on one copy, a price typed on the other: the typed price is written — the emptied cell's line says so
    os.remove('part2_summary.json')
    wb = load_workbook('report.xlsx')
    ws = wb['Dish Item']
    ws.cell(at[('Seafood', 'Beef with Scallops')], col['Large']).value = None
    ws.cell(at[('Beef', 'Beef with Scallops')], col['Large']).value = 16.25
    wb.save('edited.xlsx')
    p2 = part2(scripts, with_rules=False)
    di = ce.live('final_raw.xlsx', 'dish_item')
    c = next(c for c in p2['summary']['action5']['cleared_cells']['cells'] if c['name'] == 'Beef with Scallops')
    check('emptied on one copy, a price typed on the other: the typed price is written (16.25) and the emptied '
          'cell\'s line says so — never "live stays"',
          di['Beef with Scallops'][0]['Large'] == '$16.25' and c.get('changed_by_other_row') is True
          and c.get('live_now') == '$16.25' and 'was applied: live is now $16.25' in p2['rep'][1]
          and 'was applied: live is now $16.25' in p2['a5'][1] and 'live stays' not in p2['rep'][1]
          and 'emptied cells: 0 (+1 emptied where a price typed on the item' in p2['rep'][1]
          and 'live stays' not in p2['a5'][1] and p2['chk'][0] == 0, (di['Beef with Scallops'][0], c))


def review_cases(scripts, work):
    """Ways a change could still go missing that the review of 2026-11-18 found."""
    print('\nPart 2 — more ways a change could go missing (review): each is applied or said, and the check knows')
    fresh(work, 'p2r')
    part1(scripts)
    wb = load_workbook('report.xlsx')
    ws = wb['Dish Item']
    rows, col = dish_rows(ws)
    at = {(g, d): r for r, g, d, _s in rows}
    # 1. typed on the Price Rules tab (reference): Price of rule #1, Enabled of rule #4
    pr = wb['Price Rules']
    ph = [c.value for c in pr[4]]
    pr.cell(5, ph.index('Price') + 1).value = 0.35
    pr.cell(8, ph.index('Enabled') + 1).value = 'TRUE'
    # 2. an emptied Dish Code cell
    dc = wb['Dish Code']
    dh = [c.value for c in dc[1]]
    r_gt = next(r for r in range(2, dc.max_row + 1) if dc.cell(r, 2).value == 'General Tso Chicken')
    dc.cell(r_gt, dh.index('Large') + 1).value = None
    # 3. the Lunch column deleted (Part 1 changed Lunch Chicken with Broccoli 7.95 → 8.25)
    ws.delete_cols(col['Lunch'])
    # 4. a whole row deleted (Spring Roll)
    ws.delete_rows(at[('Appetizers', 'Spring Roll')])
    wb.save('edited.xlsx')
    wbv = load_workbook('edited.xlsx')
    from xlformula import cf_kind
    k_ = lambda r: 'RED' if r.dxf and r.dxf.font is not None and r.dxf.font.color is not None \
        and str(r.dxf.font.color.rgb).endswith('C00000') else 'other'
    pw = wbv['Price Rules']
    check('Price Rules: a typed-over cell turns red at once, an untouched one does not',
          cf_kind(wbv, pw, f"{get_column_letter(ph.index('Price') + 1)}5", k_) == 'RED'
          and cf_kind(wbv, pw, f"{get_column_letter(ph.index('Enabled') + 1)}8", k_) == 'RED'
          and cf_kind(wbv, pw, f"{get_column_letter(ph.index('Price') + 1)}6", k_) is None
          and cf_kind(wbv, pw, f"{get_column_letter(ph.index('Enabled') + 1)}5", k_) is None,
          [cf_kind(wbv, pw, c, k_) for c in ('D5', 'C8', 'D6', 'C5')])
    p2 = part2(scripts, with_rules=False)
    a5, req = p2['summary']['action5'], p2['summary']['specialist_requests']
    di = ce.live('final_raw.xlsx', 'dish_item')
    mr_live = load_workbook('final_raw.xlsx')['modifier_rule']
    typed = sorted((t['rule'], t['column'], t['now']) for t in req['rules_tab_typed']['cells'])
    check('a price / flag typed on the Price Rules tab is NOT applied (the rule keeps 0.25 / FALSE) — and said, '
          'with where to change it instead',
          typed == [('1', 'Price', '0.35'), ('4', 'Enabled', 'TRUE')]
          and mr_live.cell(4, 3).value == '$0.25' and str(mr_live.cell(7, 2).value).upper() == 'FALSE'
          and 'TYPED ON THE PRICE RULES TAB' in p2['req'][1] and 'typed on the reference tab' in p2['rep'][1],
          (typed, mr_live.cell(4, 3).value, mr_live.cell(7, 2).value))
    cl = [c for c in a5['cleared_cells']['cells'] if c.get('tab') == 'Dish Code']
    check('an emptied Dish Code cell changes nothing (C5 stays) and is said', len(cl) == 1
          and cl[0]['name'] == 'General Tso Chicken' and cl[0]['was'] == 'C5'
          and 'Dish Code row' in p2['rep'][1], cl)
    dl = [c for c in a5['ignored_input']['cells'] if "column was deleted" in c.get('why', '')]
    check("a deleted size column: Part 1's change in it is not applied (7.95 stays) and is said",
          [(c['name'], c['variant'], c['value']) for c in dl] == [('Lunch Chicken with Broccoli', 'Lunch', '8.25')]
          and di['Lunch Chicken with Broccoli'][0]['Lunch'] == '$7.95', (dl, di['Lunch Chicken with Broccoli'][0]))
    miss = [t['name'] for t in a5['rows_missing']['rows']]
    check('a row deleted from Dish Item: the dish is named — nothing was applied for it', miss == ['Spring Roll']
          and 'NO row in the report' in p2['rep'][1], miss)
    check('part2_check.py: all of it accounted for (exit 0)', p2['chk'][0] == 0, p2['chk'][1][-800:])

    def tamper(fn):
        d = '../p2r_t'
        if os.path.isdir(d):
            shutil.rmtree(d)
        shutil.copytree('.', d)
        here = os.getcwd()
        os.chdir(d)
        fn()
        out = ce.run(scripts, 'part2_check.py', 'edited.xlsx', 'raw_b.xlsx', 'tsv')
        os.chdir(here)
        return out

    def hide(key, sub):
        def fn():
            s_ = json.load(open('part2_summary.json'))
            s_[key][sub] = {'total': 0, 'cells': []} if sub != 'rows_missing' else {'total': 0, 'rows': []}
            json.dump(s_, open('part2_summary.json', 'w'))
        return fn
    rc_, o = tamper(hide('specialist_requests', 'rules_tab_typed'))
    check('the check: a Price Rules cell changed and nobody said so → exit 1', rc_ == 1 and 'Price Rules tab: rule #1'
          in o, o[-500:])
    rc_, o = tamper(hide('action5', 'cleared_cells'))
    check('the check: an emptied Dish Code cell nobody reported → exit 1',
          rc_ == 1 and 'Dish Code: General Tso Chicken [Large]' in o, o[-500:])
    rc_, o = tamper(hide('action5', 'ignored_input'))
    check("the check: a deleted column's Part 1 change nobody reported → exit 1",
          rc_ == 1 and 'Lunch Chicken with Broccoli [Lunch]' in o, o[-500:])

    def edit_tsv(tab, fn):
        def inner():
            pth = os.path.join('tsv', f'{tab}.tsv')
            rows_ = [ln.split('\t') for ln in open(pth, encoding='utf-8').read().split('\n')]
            fn(rows_)
            open(pth, 'w', encoding='utf-8').write('\n'.join('\t'.join(r) for r in rows_))
        return inner

    def zh(rows_):
        h = rows_[2]
        r = next(r for r in rows_[3:] if len(r) > 2 and r[2] == 'Egg Roll' and r[0].startswith('{'))
        r[h.index('i18n_names:zh_cn')] = '蛋卷'
    rc_, o = tamper(edit_tsv('dish_item', zh))
    check('the check: a cell that is not a price or a code changed (a name) → exit 1',
          rc_ == 1 and "column 'i18n_names:zh_cn' changed" in o, o[-500:])

    def drop_row(rows_):
        del rows_[next(i for i, r in enumerate(rows_) if len(r) > 2 and r[2] == 'Gold Leaf')]
    rc_, o = tamper(edit_tsv('modifier_item', drop_row))
    check('the check: a row removed → exit 1', rc_ == 1 and 'rows were added or removed' in o, o[-500:])

    # 5. a control character in a live name (the bridge drops it in the .xlsx, keeps it in the TSV): no false alarm
    fresh(work, 'p2r2')
    part1(scripts)
    wb = load_workbook('report.xlsx')
    ws = wb['Dish Item']
    rows, col = dish_rows(ws)
    at = {(g, d): r for r, g, d, _s in rows}
    ws.cell(at[('Seafood', 'Beef with Scallops')], col['Large']).value = 'abc'          # not a price on one copy …
    ws.cell(at[('Beef', 'Beef with Scallops')], col['Large']).value = 16                # … a real edit on the other
    wb.save('edited.xlsx')
    raw_to_tsv_orig = ce.raw_to_tsv

    def raw_to_tsv_ctrl(raw, d):
        raw_to_tsv_orig(raw, d)
        pth = os.path.join(d, 'dish_item.tsv')
        t = open(pth, encoding='utf-8').read().replace('Kung Pao Chicken', 'Kung Pao\x0b Chicken')
        open(pth, 'w', encoding='utf-8').write(t)
    ce.raw_to_tsv = raw_to_tsv_ctrl
    try:
        p2 = part2(scripts, with_rules=False)
    finally:
        ce.raw_to_tsv = raw_to_tsv_orig
    check('a control character in a live name (kept in the TSV, dropped in the .xlsx): no false alarm (exit 0)',
          p2['chk'][0] == 0, p2['chk'][1][-600:])

    def lose_edit(rows_):
        h = rows_[2]
        r = next(r for r in rows_[3:] if len(r) > 2 and r[2] == 'Beef with Scallops' and r[0].startswith('{'))
        r[h.index('Large')] = '$15.00'                  # the 16.00 edit put back: lost
    rc_, o = tamper(edit_tsv('dish_item', lose_edit))
    check("the check: a lost edit is never excused by another copy's refused cell ('abc') → exit 1",
          rc_ == 1 and 'Beef with Scallops [Large]' in o and 'nothing says why' in o, o[-500:])

    # 6. the live menu lost a size since Part 1 (its Lunch price column is gone): Part 1's change for it is said
    fresh(work, 'p2r3')
    part1(scripts)
    shutil.copy('report.xlsx', 'edited.xlsx')
    w = load_workbook('raw.xlsx')
    d_ = w['dish_item']
    li = next(i + 1 for i, c in enumerate(d_[3]) if c.value == 'Lunch' and 'unit_price' in str(d_[2][i].value or ''))
    d_.delete_cols(li)
    w.save('raw.xlsx')
    p2 = part2(scripts, with_rules=False)
    lost = [c for c in p2['summary']['action5']['ignored_input']['cells'] if c.get('variant') == 'Lunch']
    check("the live menu lost a size since Part 1: Part 1's change for it is not applied — and said; the check "
          'agrees (exit 0)',
          sorted((c['name'], c['value']) for c in lost) == [('Lunch Chicken with Broccoli', '8.25')]
          and "the live menu has no 'Lunch' size" in lost[0]['why'] and p2['chk'][0] == 0,
          (lost, p2['chk'][1][-400:]))


def older_report(scripts, work):
    print('\nA report made before this change still goes through Part 2 and its check')
    fresh(work, 'p2d')
    part1(scripts)
    wb = load_workbook('report.xlsx')
    del wb['Price Rules']
    ws = wb['Dish Item']
    hdr = [c.value for c in ws[1]]
    ws.delete_cols(hdr.index('_ref_key:status') + 1)
    ms = wb['Modifier Summary']
    ms.delete_cols([c.value for c in ms[1]].index('Price rules') + 1)
    rows, col = dish_rows(ws)
    ws.cell(next(r for r, g, d, _s in rows if d == 'Spring Roll'), col['Order']).value = 2.25
    wb.save('edited.xlsx')
    p2 = part2(scripts, with_rules=False)
    di = ce.live('final_raw.xlsx', 'dish_item')
    check('no Price Rules tab, no status column, no Price rules column: applied and checked all the same',
          p2['a5'][0] == 0 and p2['chk'][0] == 0 and di['Spring Roll'][0]['Order'] == '$2.25'
          and di['Egg Roll'][0]['Order'] == '$1.95', (p2['chk'][1][-300:], di['Spring Roll'][0]))

    wb = load_workbook('edited.xlsx')                  # older still: no system-price mirror on Dish Item
    ws = wb['Dish Item']
    for ci in sorted((i + 1 for i, c in enumerate(ws[1]) if str(c.value or '').startswith('_ref_sys_')),
                     reverse=True):
        ws.delete_cols(ci)
    wb.save('edited_old.xlsx')
    rc_, o = ce.run(scripts, 'part2_check.py', 'edited_old.xlsx', 'raw_b.xlsx', 'tsv')
    check('a report without the system-price mirror (_ref_sys_ columns) cannot be checked: exit 2 and it says so — '
          'never a false alarm, never a false OK', rc_ == 2 and 'CANNOT CHECK' in o, (rc_, o[-300:]))


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    bundle = os.path.abspath(sys.argv[1])
    scripts = os.path.join(bundle, 'menu-change-payload', 'scripts')
    work = tempfile.mkdtemp(prefix='completeness_')
    for fn in (part1_checks, closed_every_day, no_group_no_family, priced_elsewhere, part2_unedited, part2_edits, part2_two_copies, review_cases,
               older_report):
        try:
            fn(scripts, work)
        except Exception as e:                         # a crash fails the check, never hides the rest
            import traceback
            traceback.print_exc()
            check(f'{fn.__name__} ran to the end', False, repr(e))
    shutil.rmtree(work, ignore_errors=True)
    ok = sum(RESULTS)
    print(f"\ncompleteness: {ok}/{len(RESULTS)} {'PASS' if ok == len(RESULTS) else 'FAIL'}")
    return 0 if ok == len(RESULTS) else 1


if __name__ == '__main__':
    sys.exit(main())
