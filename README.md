# EVE Log to Excel

`eve_log_to_excel.py` converts an EVE Online combat log text file into a formatted Excel workbook.

It parses supported combat events, normalizes the extracted fields, and builds a workbook with summary and category-specific sheets for analysis.

## Requirements

- Python 3
- `openpyxl`

Install the dependency with:

```bash
pip install openpyxl
```

## Usage

Create an Excel workbook next to the input log:

```bash
python eve_log_to_excel.py combat_log.txt
```

Write to a specific output file:

```bash
python eve_log_to_excel.py combat_log.txt output.xlsx
```

If no output path is provided, the script writes:

```text
<input_name>_combat.xlsx
```

Example:

```text
combat_log.txt -> combat_log_combat.xlsx
```

## Input Expectations

The script expects an EVE combat log text file and looks for:

- A `Listener:` line near the top of the file to identify the local pilot
- Combat entries that match the form `[ YYYY.MM.DD HH:MM:SS ] (combat) ...`

Lines that do not match the combat pattern are ignored.

If no `Listener:` line is found in the first 10 lines, the listener is reported as `Unknown`.

## Output Workbook

The generated workbook includes these sheets:

- `All Combat Events`: every parsed event in a single table
- `Summary`: event counts, percentages, total amounts, top incoming damage dealers, top scramblers/disruptors, and top armor repairers
- `Warp Scrambles & Disruptions`
- `Damage`
- `Repairs & Support`
- `Electronic Warfare`

The event table includes these columns:

- `Timestamp`
- `Event Type`
- `Attacker Pilot`
- `Attacker Ship`
- `Attacker Corp`
- `Target Pilot`
- `Target Ship`
- `Target Corp`
- `Amount`
- `Module / Weapon`
- `Hit Quality`

## Supported Event Types

The script currently parses:

- Warp Scramble
- Warp Disruption
- Remote Armor Repair
- Remote Cap Transfer
- Energy Neutralized
- Nosferatu (Drain Out)
- Nosferatu (Drain In)
- ECM Jammed
- Damage Received
- Damage Dealt
- Miss

## Notes

- The parser strips markup-like tags from combat log lines before processing.
- It supports multiple log text variants for several event types, including rich tagged entities and compact damage entries.
- Unknown or unsupported combat messages are skipped rather than causing the run to fail.

## Running the Script

Typical output in the terminal looks like:

```text
Parsing:  combat_log.txt
Listener: Your Character
Events:   123
Writing:  combat_log_combat.xlsx
Done.
```
