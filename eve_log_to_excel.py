#!/usr/bin/env python3
"""
EVE Online Combat Log -> Excel Converter
Handles all known combat event types across log format variants.

Usage:
    python3 eve_log_to_excel.py <log_file.txt> [output.xlsx]
"""

import re
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter, defaultdict


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def strip_tags(s):
    s = re.sub(r'<[^>]+>', '', s)
    return re.sub(r'\s+', ' ', s).strip()


def parse_entity_rich(s):
    """Parse tagged block: ship [corp] [alliance] [pilot] -> (ship, corp, alliance, pilot)"""
    s = s.strip().rstrip(' -')
    tags = re.findall(r'\[([^\]]+)\]', s)
    ship_m = re.match(r'^([A-Za-z0-9\s\-\']+?)(?:\s*\[|$)', s)
    ship     = ship_m.group(1).strip() if ship_m else ''
    corp     = tags[0] if len(tags) > 0 else ''
    alliance = tags[1] if len(tags) > 1 else ''
    pilot    = tags[2] if len(tags) > 2 else ''
    return ship, corp, alliance, pilot


def parse_compact_entity(s):
    """Parse compact format: Pilot[CORP](Ship) -> (pilot, corp, ship)"""
    m = re.match(r'([^\[]+)\[([^\]]+)\]\(([^)]+)\)', s.strip())
    if m:
        return m.group(1).strip(), m.group(2).strip(), m.group(3).strip()
    return s.strip(), '', ''


# ---------------------------------------------------------------------------
# Parsing
# ---------------------------------------------------------------------------

def parse_log(log_path):
    with open(log_path, 'r', encoding='utf-8', errors='replace') as f:
        lines = f.read().splitlines()

    listener = 'Unknown'
    for line in lines[:10]:
        m = re.search(r'Listener:\s*(.+)', line)
        if m:
            listener = m.group(1).strip()
            break

    events = []

    for raw_line in lines:
        raw_line = raw_line.strip()
        ts_m = re.match(r'\[ (\d{4}\.\d{2}\.\d{2} \d{2}:\d{2}:\d{2}) \] \(combat\) (.+)', raw_line)
        if not ts_m:
            continue

        timestamp = ts_m.group(1)
        body = strip_tags(ts_m.group(2))

        e = {
            'timestamp':      timestamp,
            'type':           '',
            'attacker_pilot': '',
            'attacker_ship':  '',
            'attacker_corp':  '',
            'target_pilot':   '',
            'target_ship':    '',
            'target_corp':    '',
            'amount':         '',
            'module':         '',
            'hit_quality':    '',
        }

        # ------------------------------------------------------------------
        # 1. WARP SCRAMBLE / DISRUPTION
        # ------------------------------------------------------------------
        if 'Warp scramble attempt' in body or 'Warp disruption attempt' in body:
            e['type'] = 'Warp Scramble' if 'scramble' in body else 'Warp Disruption'

            from_split = re.split(r'\bfrom\b', body, maxsplit=1)
            if len(from_split) < 2:
                events.append(e)
                continue
            after_from = from_split[1].strip()

            if after_from.startswith('you'):
                # Listener is attacker
                to_split = re.split(r'\bto\b', after_from, maxsplit=1)
                tgt = to_split[1].strip() if len(to_split) > 1 else ''
                tgt_ship, tgt_corp, _, tgt_pilot = parse_entity_rich(tgt)
                e['attacker_pilot'] = listener
                e['target_ship']    = tgt_ship
                e['target_corp']    = tgt_corp
                e['target_pilot']   = tgt_pilot
            else:
                to_split = re.split(r'\bto\b', after_from, maxsplit=1)
                atk_ship, atk_corp, _, atk_pilot = parse_entity_rich(to_split[0])
                e['attacker_ship']  = atk_ship
                e['attacker_corp']  = atk_corp
                e['attacker_pilot'] = atk_pilot

                tgt_raw = to_split[1].strip() if len(to_split) > 1 else ''
                if re.match(r'you[! ]?$', tgt_raw.rstrip(' -!')):
                    e['target_pilot'] = listener
                    e['target_ship']  = 'Self'
                else:
                    tgt_ship, tgt_corp, _, tgt_pilot = parse_entity_rich(tgt_raw)
                    e['target_ship']   = tgt_ship
                    e['target_corp']   = tgt_corp
                    e['target_pilot']  = tgt_pilot

            events.append(e)

        # ------------------------------------------------------------------
        # 2. REMOTE ARMOR REPAIR
        #    Old format: "NNN remote armor repaired to <entity>"   (listener is repairer)
        #    New format: "NNN remote armor repaired by <entity>"   (listener is target)
        # ------------------------------------------------------------------
        elif 'remote armor repaired' in body:
            e['type'] = 'Remote Armor Repair'
            amt_m = re.search(r'(\d[\d,]*)\s+remote armor repaired', body)
            e['amount'] = int(amt_m.group(1).replace(',', '')) if amt_m else 0

            if ' repaired to ' in body:
                parts = re.split(r'\brepaired to\b', body, maxsplit=1)
                tgt_ship, tgt_corp, _, tgt_pilot = parse_entity_rich(parts[1])
                module_m = re.search(r'-\s+(.+)$', parts[1])
                e['attacker_pilot'] = listener
                e['target_ship']    = tgt_ship
                e['target_corp']    = tgt_corp
                e['target_pilot']   = tgt_pilot
            else:
                parts = re.split(r'\brepaired by\b', body, maxsplit=1)
                remainder = parts[1] if len(parts) > 1 else ''
                # strip trailing module from entity block
                dash_idx = remainder.rfind(' - ')
                entity_str = remainder[:dash_idx] if dash_idx != -1 else remainder
                module_str = remainder[dash_idx+3:].strip() if dash_idx != -1 else ''
                src_ship, src_corp, _, src_pilot = parse_entity_rich(entity_str)
                e['attacker_ship']  = src_ship
                e['attacker_corp']  = src_corp
                e['attacker_pilot'] = src_pilot
                e['target_pilot']   = listener
                e['target_ship']    = 'Self'
                e['module']         = module_str

            if not e['module']:
                module_m = re.search(r'-\s+([A-Z][^\-]*(Repairer|Repair)[^\-]*)$', body, re.IGNORECASE)
                if module_m:
                    e['module'] = module_m.group(1).strip()

            events.append(e)

        # ------------------------------------------------------------------
        # 3. REMOTE CAP TRANSFER
        # ------------------------------------------------------------------
        elif 'remote capacitor transmitted' in body:
            e['type'] = 'Remote Cap Transfer'
            amt_m = re.search(r'(\d[\d,]*)\s+remote capacitor', body)
            e['amount'] = int(amt_m.group(1).replace(',', '')) if amt_m else 0
            parts = re.split(r'\btransmitted by\b', body, maxsplit=1)
            remainder = parts[1] if len(parts) > 1 else ''
            dash_idx = remainder.rfind(' - ')
            entity_str = remainder[:dash_idx] if dash_idx != -1 else remainder
            module_str = remainder[dash_idx+3:].strip() if dash_idx != -1 else ''
            src_ship, src_corp, _, src_pilot = parse_entity_rich(entity_str)
            e['attacker_ship']  = src_ship
            e['attacker_corp']  = src_corp
            e['attacker_pilot'] = src_pilot
            e['target_pilot']   = listener
            e['target_ship']    = 'Self'
            e['module']         = module_str
            events.append(e)

        # ------------------------------------------------------------------
        # 4. ENERGY NEUTRALIZED (listener is the neut-er)
        # ------------------------------------------------------------------
        elif 'energy neutralized' in body:
            e['type'] = 'Energy Neutralized'
            amt_m = re.search(r'([\d,]+)\s+GJ', body)
            e['amount'] = int(amt_m.group(1).replace(',', '')) if amt_m else 0
            parts = re.split(r'energy neutralized\s+', body, maxsplit=1)
            remainder = parts[1] if len(parts) > 1 else ''
            dash_idx = remainder.rfind(' - ')
            entity_str = remainder[:dash_idx] if dash_idx != -1 else remainder
            module_str = remainder[dash_idx+3:].strip() if dash_idx != -1 else ''
            tgt_ship, tgt_corp, _, tgt_pilot = parse_entity_rich(entity_str)
            e['attacker_pilot'] = listener
            e['target_ship']    = tgt_ship
            e['target_corp']    = tgt_corp
            e['target_pilot']   = tgt_pilot
            e['module']         = module_str
            events.append(e)

        # ------------------------------------------------------------------
        # 5. NOSFERATU OUT — listener draining enemy cap
        #    "-NNN GJ energy drained to <entity>"
        # ------------------------------------------------------------------
        elif 'energy drained to' in body:
            e['type'] = 'Nosferatu (Drain Out)'
            amt_m = re.search(r'([\-\d,]+)\s+GJ', body)
            raw = amt_m.group(1).replace(',', '').lstrip('-') if amt_m else '0'
            e['amount'] = int(raw) if raw.isdigit() else 0
            parts = re.split(r'energy drained to\s+', body, maxsplit=1)
            remainder = parts[1] if len(parts) > 1 else ''
            dash_idx = remainder.rfind(' - ')
            entity_str = remainder[:dash_idx] if dash_idx != -1 else remainder
            module_str = remainder[dash_idx+3:].strip() if dash_idx != -1 else ''
            tgt_ship, tgt_corp, _, tgt_pilot = parse_entity_rich(entity_str)
            e['attacker_pilot'] = listener
            e['target_ship']    = tgt_ship
            e['target_corp']    = tgt_corp
            e['target_pilot']   = tgt_pilot
            e['module']         = module_str
            events.append(e)

        # ------------------------------------------------------------------
        # 6. NOSFERATU IN — enemy draining listener cap
        #    "+NNN GJ energy drained from <entity>"
        # ------------------------------------------------------------------
        elif 'energy drained from' in body:
            e['type'] = 'Nosferatu (Drain In)'
            amt_m = re.search(r'([\+\d,]+)\s+GJ', body)
            raw = amt_m.group(1).replace(',', '').lstrip('+') if amt_m else '0'
            e['amount'] = int(raw) if raw.isdigit() else 0
            parts = re.split(r'energy drained from\s+', body, maxsplit=1)
            remainder = parts[1] if len(parts) > 1 else ''
            dash_idx = remainder.rfind(' - ')
            entity_str = remainder[:dash_idx] if dash_idx != -1 else remainder
            module_str = remainder[dash_idx+3:].strip() if dash_idx != -1 else ''
            src_ship, src_corp, _, src_pilot = parse_entity_rich(entity_str)
            e['attacker_ship']  = src_ship
            e['attacker_corp']  = src_corp
            e['attacker_pilot'] = src_pilot
            e['target_pilot']   = listener
            e['target_ship']    = 'Self'
            e['module']         = module_str
            events.append(e)

        # ------------------------------------------------------------------
        # 7. ECM JAMMED
        # ------------------------------------------------------------------
        elif re.search(r"you'?re\s+jammed", body, re.IGNORECASE):
            e['type'] = 'ECM Jammed'
            parts = re.split(r'\bjammed by\b', body, maxsplit=1)
            remainder = parts[1] if len(parts) > 1 else ''
            dash_idx = remainder.rfind(' - ')
            entity_str = remainder[:dash_idx] if dash_idx != -1 else remainder
            module_str = remainder[dash_idx+3:].strip() if dash_idx != -1 else ''
            src_ship, src_corp, _, src_pilot = parse_entity_rich(entity_str)
            e['attacker_ship']  = src_ship
            e['attacker_corp']  = src_corp
            e['attacker_pilot'] = src_pilot
            e['target_pilot']   = listener
            e['target_ship']    = 'Self'
            e['module']         = module_str
            events.append(e)

        # ------------------------------------------------------------------
        # 8. DAMAGE RECEIVED
        #    "NNN from Pilot[CORP](Ship) - Weapon - HitQuality"
        # ------------------------------------------------------------------
        elif re.match(r'[\d,]+ from ', body):
            e['type'] = 'Damage Received'
            amt_m = re.match(r'([\d,]+) from ', body)
            e['amount'] = int(amt_m.group(1).replace(',', '')) if amt_m else 0
            rest = re.sub(r'^[\d,]+ from ', '', body).strip()
            parts = rest.split(' - ', 2)
            atk_pilot, atk_corp, atk_ship = parse_compact_entity(parts[0])
            e['attacker_pilot'] = atk_pilot
            e['attacker_corp']  = atk_corp
            e['attacker_ship']  = atk_ship
            e['target_pilot']   = listener
            e['target_ship']    = 'Self'
            e['module']         = parts[1].strip() if len(parts) > 1 else ''
            e['hit_quality']    = parts[2].strip() if len(parts) > 2 else ''
            events.append(e)

        # ------------------------------------------------------------------
        # 9. DAMAGE DEALT
        #    "NNN to Pilot[CORP](Ship) - Weapon - HitQuality"
        # ------------------------------------------------------------------
        elif re.match(r'[\d,]+ to ', body):
            e['type'] = 'Damage Dealt'
            amt_m = re.match(r'([\d,]+) to ', body)
            e['amount'] = int(amt_m.group(1).replace(',', '')) if amt_m else 0
            rest = re.sub(r'^[\d,]+ to ', '', body).strip()
            parts = rest.split(' - ', 2)
            tgt_pilot, tgt_corp, tgt_ship = parse_compact_entity(parts[0])
            e['attacker_pilot'] = listener
            e['target_pilot']   = tgt_pilot
            e['target_corp']    = tgt_corp
            e['target_ship']    = tgt_ship
            e['module']         = parts[1].strip() if len(parts) > 1 else ''
            e['hit_quality']    = parts[2].strip() if len(parts) > 2 else ''
            events.append(e)

        # ------------------------------------------------------------------
        # 10. MISSES
        #     "Drone belonging to Pilot misses you completely - Weapon"
        #     "Your Weapon misses Target completely - Weapon"
        # ------------------------------------------------------------------
        elif 'misses' in body.lower() and 'completely' in body.lower():
            e['type']   = 'Miss'
            e['amount'] = 0
            m_in  = re.match(r'(.+?)\s+belonging to\s+(.+?)\s+misses you completely\s+-\s+(.+)', body, re.IGNORECASE)
            m_out = re.match(r"Your\s+(.+?)\s+misses\s+(.+?)\s+completely\s+-\s+(.+)", body, re.IGNORECASE)
            if m_in:
                e['attacker_pilot'] = m_in.group(2).strip()
                e['module']         = m_in.group(3).strip()
                e['target_pilot']   = listener
                e['target_ship']    = 'Self'
            elif m_out:
                e['attacker_pilot'] = listener
                e['target_pilot']   = m_out.group(2).strip()
                e['module']         = m_out.group(3).strip()
            else:
                e['attacker_pilot'] = body[:80]
            events.append(e)

    return listener, events


# ---------------------------------------------------------------------------
# Excel Building
# ---------------------------------------------------------------------------

DARK_HEADER = "1F3864"

TYPE_COLORS = {
    'Warp Scramble':         'FFD966',
    'Warp Disruption':       'F4B942',
    'Remote Armor Repair':   'A9D18E',
    'Remote Cap Transfer':   '9DC3E6',
    'Energy Neutralized':    'FF7C7C',
    'Nosferatu (Drain Out)': 'FFB3B3',
    'Nosferatu (Drain In)':  'FFE0B2',
    'ECM Jammed':            'E2BEFF',
    'Damage Received':       'FFCCCC',
    'Damage Dealt':          'C6EFCE',
    'Miss':                  'EDEDED',
}

SHEET_GROUPS = {
    'Warp Scrambles & Disruptions': ('Warp Scramble', 'Warp Disruption'),
    'Damage':                       ('Damage Received', 'Damage Dealt', 'Miss'),
    'Repairs & Support':            ('Remote Armor Repair', 'Remote Cap Transfer'),
    'Electronic Warfare':           ('Energy Neutralized', 'Nosferatu (Drain Out)', 'Nosferatu (Drain In)', 'ECM Jammed'),
}

ALL_COLS = [
    ('Timestamp',       'timestamp'),
    ('Event Type',      'type'),
    ('Attacker Pilot',  'attacker_pilot'),
    ('Attacker Ship',   'attacker_ship'),
    ('Attacker Corp',   'attacker_corp'),
    ('Target Pilot',    'target_pilot'),
    ('Target Ship',     'target_ship'),
    ('Target Corp',     'target_corp'),
    ('Amount',          'amount'),
    ('Module / Weapon', 'module'),
    ('Hit Quality',     'hit_quality'),
]
ALL_WIDTHS = [20, 22, 22, 22, 14, 22, 22, 14, 10, 35, 16]


def _thin_border():
    t = Side(style='thin', color='FFFFFF')
    return Border(left=t, right=t, top=t, bottom=t)


def apply_header(ws, headers, row=1):
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=col, value=h)
        c.font      = Font(name='Arial', bold=True, color='FFFFFF', size=10)
        c.fill      = PatternFill('solid', start_color=DARK_HEADER)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border    = _thin_border()


def hdr_cell(ws, row, col, val):
    c = ws.cell(row=row, column=col, value=val)
    c.font      = Font(name='Arial', bold=True, color='FFFFFF', size=10)
    c.fill      = PatternFill('solid', start_color=DARK_HEADER)
    c.alignment = Alignment(horizontal='center', vertical='center')
    return c


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_event_rows(ws, events, cols):
    headers = [c[0] for c in cols]
    apply_header(ws, headers)
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    for r, e in enumerate(events, 2):
        color = TYPE_COLORS.get(e['type'], 'FFFFFF')
        for col_idx, (hdr, key) in enumerate(cols, 1):
            val = e.get(key, '')
            c = ws.cell(row=r, column=col_idx, value=val)
            c.font      = Font(name='Arial', size=9, bold=(col_idx == 2))
            c.fill      = PatternFill('solid', start_color=color if col_idx == 2 else ('F5F5F5' if r % 2 == 0 else 'FFFFFF'))
            c.alignment = Alignment(vertical='center')
            if key == 'amount' and isinstance(val, int):
                c.number_format = '#,##0'


def build_excel(listener, events, output_path):
    wb = openpyxl.Workbook()

    # Sheet 1: All Events
    ws1 = wb.active
    ws1.title = "All Combat Events"
    write_event_rows(ws1, events, ALL_COLS)
    set_col_widths(ws1, ALL_WIDTHS)

    # Sheet 2: Summary
    ws2 = wb.create_sheet("Summary")
    ws2['A1'] = 'EVE Online Combat Log Summary'
    ws2['A1'].font = Font(name='Arial', bold=True, size=14, color=DARK_HEADER)
    ws2.merge_cells('A1:F1')
    ws2.row_dimensions[1].height = 24

    session_str = (
        f"Session: {listener}  |  {events[0]['timestamp']} to {events[-1]['timestamp']}"
        if events else f"Session: {listener}"
    )
    ws2['A2'] = session_str
    ws2['A2'].font = Font(name='Arial', italic=True, size=10)
    ws2.merge_cells('A2:F2')

    ws2['A4'] = 'Event Type Breakdown'
    ws2['A4'].font = Font(name='Arial', bold=True, size=11, color=DARK_HEADER)
    for col, h in enumerate(['Event Type', 'Count', '% of Events', 'Total Amount'], 1):
        hdr_cell(ws2, 5, col, h)

    type_counts  = Counter(e['type'] for e in events)
    type_amounts = defaultdict(int)
    for e in events:
        amt = e.get('amount', 0)
        if isinstance(amt, int):
            type_amounts[e['type']] += amt

    total = len(events)
    total_row_idx = 6 + len(type_counts)

    for r, (t, c) in enumerate(sorted(type_counts.items(), key=lambda x: -x[1]), 6):
        ws2.cell(row=r, column=1, value=t).font       = Font(name='Arial', size=10)
        ws2.cell(row=r, column=2, value=c).font       = Font(name='Arial', size=10)
        ws2.cell(row=r, column=3, value=f'=B{r}/B{total_row_idx}')
        ws2.cell(row=r, column=3).number_format        = '0.0%'
        ws2.cell(row=r, column=3).font                 = Font(name='Arial', size=10)
        ws2.cell(row=r, column=4, value=type_amounts[t]).font = Font(name='Arial', size=10)
        ws2.cell(row=r, column=4).number_format        = '#,##0'
        color = TYPE_COLORS.get(t, 'FFFFFF')
        for col in range(1, 5):
            ws2.cell(row=r, column=col).fill = PatternFill('solid', start_color=color)

    for col, val in enumerate(['TOTAL', total, 1.0, sum(type_amounts.values())], 1):
        c = ws2.cell(row=total_row_idx, column=col, value=val)
        c.font = Font(name='Arial', bold=True, size=10)
        if col == 3: c.number_format = '0.0%'
        if col == 4: c.number_format = '#,##0'

    # Top damage dealers
    row_cursor = total_row_idx + 3
    ws2.cell(row=row_cursor, column=1, value='Top 10 Damage Dealers (incoming)').font = Font(name='Arial', bold=True, size=11, color=DARK_HEADER)
    row_cursor += 1
    for col, h in enumerate(['Pilot', 'Ship', 'Corp', 'Hits', 'Total Damage', 'Avg Dmg'], 1):
        hdr_cell(ws2, row_cursor, col, h)
    row_cursor += 1
    dmg_in = defaultdict(lambda: [0, 0])
    for e in events:
        if e['type'] == 'Damage Received':
            key = (e.get('attacker_pilot',''), e.get('attacker_ship',''), e.get('attacker_corp',''))
            dmg_in[key][0] += 1
            amt = e.get('amount', 0)
            dmg_in[key][1] += int(amt) if isinstance(amt, int) else 0
    for (pilot, ship, corp), (hits, total_dmg) in sorted(dmg_in.items(), key=lambda x: -x[1][1])[:10]:
        fill = PatternFill('solid', start_color='FFE4E4')
        avg = f'=E{row_cursor}/D{row_cursor}' if hits > 0 else 0
        for col, val in enumerate([pilot, ship, corp, hits, total_dmg, avg], 1):
            c = ws2.cell(row=row_cursor, column=col, value=val)
            c.font = Font(name='Arial', size=9)
            c.fill = fill
            if col in (5, 6): c.number_format = '#,##0'
        row_cursor += 1

    # Top warp scramblers
    row_cursor += 2
    ws2.cell(row=row_cursor, column=1, value='Top 10 Warp Scramblers / Disruptors').font = Font(name='Arial', bold=True, size=11, color=DARK_HEADER)
    row_cursor += 1
    for col, h in enumerate(['Pilot', 'Ship', 'Corp', 'Target Pilot', 'Count'], 1):
        hdr_cell(ws2, row_cursor, col, h)
    row_cursor += 1
    sc_counter = Counter(
        (e.get('attacker_pilot',''), e.get('attacker_ship',''), e.get('attacker_corp',''), e.get('target_pilot',''))
        for e in events if e['type'] in ('Warp Scramble', 'Warp Disruption')
    )
    for (pilot, ship, corp, tgt), cnt in sc_counter.most_common(10):
        fill = PatternFill('solid', start_color='FFF2CC')
        for col, val in enumerate([pilot, ship, corp, tgt, cnt], 1):
            c = ws2.cell(row=row_cursor, column=col, value=val)
            c.font = Font(name='Arial', size=9)
            c.fill = fill
        row_cursor += 1

    # Top armor repairers
    row_cursor += 2
    ws2.cell(row=row_cursor, column=1, value='Top Armor Repairers (by HP repaired)').font = Font(name='Arial', bold=True, size=11, color=DARK_HEADER)
    row_cursor += 1
    for col, h in enumerate(['Pilot', 'Source Ship', 'Target Pilot', 'Reps', 'Total HP', 'Avg/Rep'], 1):
        hdr_cell(ws2, row_cursor, col, h)
    row_cursor += 1
    rep_data = defaultdict(lambda: [0, 0])
    for e in events:
        if e['type'] == 'Remote Armor Repair':
            key = (e.get('attacker_pilot',''), e.get('attacker_ship',''), e.get('target_pilot',''))
            rep_data[key][0] += 1
            amt = e.get('amount', 0)
            rep_data[key][1] += int(amt) if isinstance(amt, int) else 0
    for (pilot, ship, tgt_pilot), (reps, total_hp) in sorted(rep_data.items(), key=lambda x: -x[1][1])[:15]:
        fill = PatternFill('solid', start_color='E2EFDA')
        avg = f'=E{row_cursor}/D{row_cursor}' if reps > 0 else 0
        for col, val in enumerate([pilot, ship, tgt_pilot, reps, total_hp, avg], 1):
            c = ws2.cell(row=row_cursor, column=col, value=val)
            c.font = Font(name='Arial', size=9)
            c.fill = fill
            if col in (5, 6): c.number_format = '#,##0'
        row_cursor += 1

    set_col_widths(ws2, [28, 22, 12, 22, 15, 15])

    # Sheets 3-6: Focused sub-sheets
    for sheet_name, type_tuple in SHEET_GROUPS.items():
        ws = wb.create_sheet(sheet_name)
        filtered = [e for e in events if e['type'] in type_tuple]
        cols = ALL_COLS if sheet_name == 'Damage' else [c for c in ALL_COLS if c[0] != 'Hit Quality']
        widths = ALL_WIDTHS if sheet_name == 'Damage' else ALL_WIDTHS[:-1]
        write_event_rows(ws, filtered, cols)
        set_col_widths(ws, widths)

    wb.save(output_path)
    return len(events)


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("Usage: python3 eve_log_to_excel.py <log_file.txt> [output.xlsx]")
        sys.exit(1)

    log_path    = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) >= 3 else log_path.rsplit('.', 1)[0] + '_combat.xlsx'

    print(f"Parsing:  {log_path}")
    listener, events = parse_log(log_path)
    print(f"Listener: {listener}")
    print(f"Events:   {len(events)}")

    for t, c in sorted(Counter(e['type'] for e in events).items(), key=lambda x: -x[1]):
        print(f"  {c:5d}  {t}")

    print(f"Writing:  {output_path}")
    build_excel(listener, events, output_path)
    print("Done.")
