"""
Fix CF priority ordering in ReportCardGUI.py for Class XI.
Replaces the "Conditional formatting (unchanged)" block with a restructured
version that adds invalid-value CF FIRST (highest priority), then not-opted
CF, with banding to be added LAST via a separate step.
"""
with open('ReportCardGUI.py', 'rb') as f:
    content = f.read()

# Locate the old block: from the garbled comment to just before 'Remove any old DV'
old_comment = b'Conditional formatting (unchanged)'
start = content.find(old_comment)
if start == -1:
    print("ERROR: Could not find target block!")
    exit(1)

line_start = content.rfind(b'\n', 0, start) + 1
remove_dv_marker = b'Remove any old DV on this column'
end_idx = content.find(remove_dv_marker, start)
if end_idx == -1:
    print("ERROR: Could not find end marker!")
    exit(1)
end_line_start = content.rfind(b'\n', 0, end_idx) + 1

print(f"Replacing bytes {line_start} to {end_line_start} ({end_line_start - line_start} bytes)")

new_block = (
    b"            # \xe2\x94\x80\xe2\x94\x80 CF PRIORITY ORDER (first added = highest priority in Excel) \xe2\x94\x80\xe2\x94\x80\n"
    b"            #   1. Invalid value highlight (red)  <- FIRST = HIGHEST PRIORITY\n"
    b"            #   2. Not-opted cell warning (orange) <- second\n"
    b"            #   3. Not-opted cell grey layout     <- third\n"
    b"            #   4. Banded rows (blue)             <- LAST = LOWEST (added after DV below)\n"
    b"            # This ensures paste-invalid values are always RED on every row.\n"
    b"\n"
    b"            # \xe2\x94\x80\xe2\x94\x80 Step 1: Invalid-value CF (HIGHEST PRIORITY \xe2\x80\x94 added first) \xe2\x94\x80\xe2\x94\x80\n"
    b"\n"
    b"            iv_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')\n"
    b"\n"
    b"            iv_font = Font(color='9C0006', bold=True)\n"
    b"\n"
    b"            cf_inv_f = (\n"
    b"\n"
    b"                f'=AND(NOT(ISBLANK({cl}2)),'\n"
    b"\n"
    b"                f'UPPER({cl}2)<>\"NA\",UPPER({cl}2)<>\"AB\",'\n"
    b"\n"
    b"                f'OR(NOT(ISNUMBER({cl}2)),{cl}2<0,{cl}2>{mx_ref}))'\n"
    b"\n"
    b"            )\n"
    b"\n"
    b"            if len(cf_inv_f) <= 255:\n"
    b"\n"
    b"                ws.conditional_formatting.add(\n"
    b"\n"
    b"                    rng,\n"
    b"\n"
    b"                    FormulaRule(formula=[cf_inv_f], fill=iv_fill, font=iv_font, stopIfTrue=True)\n"
    b"\n"
    b"                )\n"
    b"\n"
    b"            # \xe2\x94\x80\xe2\x94\x80 Step 2: Not-opted CFs (medium priority) \xe2\x94\x80\xe2\x94\x80\n"
    b"\n"
    b"            ws.conditional_formatting.add(rng, FormulaRule(\n"
    b"\n"
    b"                formula=[f'AND(Subject_Combination!{cl}5=\"{CROSS}\",{cl}2<>\"\")'],\n"
    b"\n"
    b"                fill=PatternFill(start_color=colors['wn'], end_color=colors['wn'], fill_type='solid'),\n"
    b"\n"
    b"                font=Font(color='FF0000', bold=True), stopIfTrue=True))\n"
    b"\n"
    b"            ws.conditional_formatting.add(rng, FormulaRule(\n"
    b"\n"
    b"                formula=[f'Subject_Combination!{cl}5=\"{CROSS}\"'],\n"
    b"\n"
    b"                fill=PatternFill(start_color=colors['dc'], end_color=colors['dc'], fill_type='solid'),\n"
    b"\n"
    b"                font=Font(color=colors['df'], italic=True),\n"
    b"\n"
    b"                border=Border(\n"
    b"\n"
    b"                    left=Side(style='thin', color=colors['br']),\n"
    b"\n"
    b"                    right=Side(style='thin', color=colors['br']),\n"
    b"\n"
    b"                    top=Side(style='thin', color=colors['br']),\n"
    b"\n"
    b"                    bottom=Side(style='thin', color=colors['br'])),\n"
    b"\n"
    b"                stopIfTrue=False))\n"
    b"\n"
    b"            # \xe2\x94\x80\xe2\x94\x80 Step 3: Remove any old DV on this column \xe2\x94\x80\xe2\x94\x80\n"
)

new_content = content[:line_start] + new_block + content[end_line_start:]
with open('ReportCardGUI.py', 'wb') as f:
    f.write(new_content)
print(f"Done. File size: {len(content)} -> {len(new_content)} bytes")
print("CF priority order fixed: invalid(1st/high) > not-opted(2nd) > banding(last/low)")
