---
name: consumable-counter
description: >
  Generate a formatted Excel consumable list from any lab protocol PDF.
  Use this skill whenever a user uploads or references a protocol, assay guide,
  kit IFU, or SOP and wants to know what consumables, tips, or reagents are needed
  for a given number of samples. Triggers on phrases like: "make a consumable list",
  "what do I need for X samples", "count the tips", "reagent quantities for N samples",
  "prep list for the protocol", or when the user shares a PDF and asks what to order or prepare.
  Works for any molecular biology, genomics, or cell biology protocol — not limited to specific kits.
---

# Consumable Counter Skill

Given a lab protocol PDF and a sample count, produce a complete, formatted Excel consumable list
with tip counts broken down by size, reagent volumes with overage, and adaptive sections that
reflect what the protocol actually requires.

---

## Step 1 — Read the Protocol PDF

Read ALL pages of the PDF. You are looking for:

- Every pipetting action: what reagent, what volume, into/from what vessel
- The order of steps (Lyse → Wash → Elute, etc.)
- Which reagents are kit-supplied vs. user-supplied
- Any buffer preparation steps (e.g., "add EtOH to concentrate before first use")
- Required equipment and plasticware (plates, tubes, magnetic stands, thermomixers)
- Any notes about step repetitions (e.g., "wash twice", "repeat aspirate")

**Tip:** Read section by section. If the PDF is long, focus on the main protocol table/steps section
and the materials/reagents list. Skip regulatory/warranty/storage sections unless they affect quantities.

---

## Step 2 — Build the Tip Count Table

### Tip Size Classification (strict volume boundaries)

| Volume range (per dispense) | Tip size to assign |
|---|---|
| ≤ 2 µL | 0.1–2 µL tips |
| 2.1 – 10 µL | 0.5–10 µL tips |
| 10.1 – 20 µL | 2–20 µL tips |
| 20.1 – 200 µL | 20–200 µL tips |
| 200.1 – 1000 µL | 100–1000 µL tips |
| > 1000 µL | Multiple 100–1000 µL dispenses (count separately) |

**Boundary rule:** If a volume sits exactly on a boundary (e.g., exactly 20 µL), assign to the
SMALLER size (so 20 µL → 2–20 µL tip). The smaller tip gives better accuracy at that volume.

**Large volumes:** If a single dispense exceeds 1000 µL, split into multiple 100–1000 µL tip
actions (e.g., 1600 µL = 2 tip actions of 800 µL each). Count each action separately.

### Tip Reuse Rule

- **Change tip** between: different reagents, different source wells, different sample wells.
- **Keep the same tip** (don't count a new tip) when: performing multiple sub-aspirations
  from the same well within the same continuous action (e.g., aspirating 1600 µL from well A1
  in two 800 µL pulls without moving the tip between samples).
- **When unsure**, count conservatively (new tip = safer assumption for cross-contamination risk).

### Counting tips per step

```
tips for step = number_of_samples × tip_changes_per_sample
```

For multichannel use (standard in 96-well plate protocols):
- Tips change per ROW dispensed, not per individual well
- 48 samples in a 96-well plate = 6 rows of 8 = 6 tip changes × 8 tips = 48 tips per step
- So: tips per step = number_of_samples (in terms of individual tip count)

### Tip rack rounding

```
racks needed = ceil(total_tips / 96)
```

Always round UP to the nearest full rack (1 rack = 96 tips).

---

## Step 3 — Calculate Reagent Volumes

For each reagent:

```
volume_needed = (volume_per_sample × number_of_samples) × 1.05
```

Round up to a clean number:
- < 1 mL: round up to nearest 0.1 mL
- 1–10 mL: round up to nearest 0.5 mL
- > 10 mL: round up to nearest 1 mL

For **buffer preparation** steps (e.g., adding EtOH to a concentrate):
- Note the preparation instructions separately
- List the additive (e.g., EtOH) as a user-supplied reagent with the volume needed for prep

---

## Step 4 — Categorize Items

Determine which of these sections apply to this protocol. Only include sections with actual items:

1. **Plasticware & Consumables** — plates, tubes, tip boxes, sealers, collection vessels
2. **Reagents — Kit-Supplied** — reagents that come with the kit (if protocol is from a kit)
3. **Reagents — User-Supplied** — things the user must provide (EtOH, water, PBS, TE buffer, etc.)
4. **Additional Instruments & Equipment** — magnetic plates, thermomixers, centrifuges, vortexers

If the protocol has NO kit-supplied reagents (e.g., it's a generic SOP), skip that section.
If there are no user-supplied reagents, skip that section. Adapt to what's actually there.

---

## Step 5 — Build the Excel File

Use openpyxl. Run the output through recalc.py to verify zero formula errors.

### Visual format (match this exactly)

**Colors:**
- Title bar: background `404040` (dark gray), white bold text, size 12
- Subtitle: background `EFEFEF`, italic gray text, size 9
- Column header row: background `404040`, white bold text
- Qty column header: background `F4B942` (orange), white bold text
- Sample count sub-header under Qty: background `FFD966` (yellow), dark amber bold text
- Section banners: background `595959` (medium gray), white bold text — merged across all 4 columns
- Alternating rows: white `FFFFFF` / light gray `F2F2F2`

**Column widths:**
- A (No.): 5.5
- B (Item): 44
- C (Supplier / Cat. No.): 27
- D (Qty): 26

**Row structure:**
- Row 1: Protocol/kit name (title bar, merged A:D)
- Row 2: Subtitle with kit cat no, protocol summary (subtitle bar, merged A:D)
- Row 3: Spacer (height 6)
- Row 4: Column headers (No. | Item | Supplier / Cat. No. | Qty)
- Row 5: Sub-header (blank × 3 | "N samples in one run")
- Row 6+: Section header, then item rows

**Item description format (column B):**
For tip rows, always show the full step-by-step breakdown:
```
Pipette Tips, 20-200 uL (Filter / Sterile)
  . Step name (volume x N samples) = N tips
  . Step name (volume x N samples) = N tips
  TOTAL: N tips -> X racks
```

For reagent rows:
```
Reagent Name (kit abbreviation if applicable)
[volume per sample x N samples = total -> use Y mL]
```

**Row heights:**
- Title row: 24
- Subtitle: 16
- Section headers: 20
- Standard item rows: 32
- Tip rows with multi-line breakdown: scale to content (approx 13 pts per line)

### Code template

```python
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import math

wb = Workbook()
ws = wb.active

# Colors
DARK = "404040"; ORANGE = "F4B942"; YELLOW = "FFD966"
SECTION_BG = "595959"; WHITE = "FFFFFF"
LIGHT_GRAY = "F2F2F2"; MID_GRAY = "D9D9D9"

def make_border():
    s = Side(border_style="thin", color="000000")
    return Border(left=s, right=s, top=s, bottom=s)

def fill(c): return PatternFill("solid", start_color=c, fgColor=c)
def font(bold=False, color="000000", size=10, italic=False):
    return Font(bold=bold, color=color, size=size, name="Arial", italic=italic)
def align(h="center", v="center", wrap=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

ws.column_dimensions["A"].width = 5.5
ws.column_dimensions["B"].width = 44
ws.column_dimensions["C"].width = 27
ws.column_dimensions["D"].width = 26

def section_header(row, label):
    ws.merge_cells(f"A{row}:D{row}")
    ws[f"A{row}"].value = label
    ws[f"A{row}"].font = Font(bold=True, color=WHITE, size=10, name="Arial")
    ws[f"A{row}"].fill = fill(SECTION_BG)
    ws[f"A{row}"].alignment = align(h="left")
    ws[f"A{row}"].border = make_border()
    ws.row_dimensions[row].height = 20

def item_row(row, num, item, supplier, qty, alt_bg=False, height=32):
    bg = LIGHT_GRAY if alt_bg else WHITE
    for col in ["A","B","C","D"]:
        ws[f"{col}{row}"].fill = fill(bg)
        ws[f"{col}{row}"].border = make_border()
    ws[f"A{row}"].value = num; ws[f"A{row}"].font = font(bold=True); ws[f"A{row}"].alignment = align()
    ws[f"B{row}"].value = item; ws[f"B{row}"].font = font(size=9); ws[f"B{row}"].alignment = align(h="left")
    ws[f"C{row}"].value = supplier; ws[f"C{row}"].font = font(size=9); ws[f"C{row}"].alignment = align()
    ws[f"D{row}"].value = qty; ws[f"D{row}"].font = font(bold=True); ws[f"D{row}"].alignment = align()
    ws.row_dimensions[row].height = height
```

Adapt the item data, section headers, and row numbers to what the protocol actually requires.

---

## Step 6 — Recalculate & Verify

Run the recalc script (if available):
```bash
python /path/to/skills/xlsx/scripts/recalc.py <output_file>.xlsx 30
```

Confirm `"status": "success"` and `"total_errors": 0` before delivering the file.

---

## Output

Save the file to the outputs folder and share a `computer://` link.
Briefly summarize the tip totals in the chat (one line per size category).
Do NOT write an extensive explanation of the file — the user can open it.

---

## Common Edge Cases

- **Volume listed as a range** (e.g., "50–100 µL"): use the higher value for conservative tip sizing,
  use the midpoint for volume calculations.
- **"To volume" / variable volume steps** (e.g., "add water to 200 µL"): calculate the delta
  (200 µL minus previous volume) for tip count and reagent volume.
- **Repeated washes** (e.g., "repeat step 4 twice"): multiply the tip count and reagent volume
  by the number of repetitions.
- **Optional steps**: list them with "(optional)" in the item name and note them as "As needed" in the Qty column.
- **No kit context** (generic SOP): skip the "Kit-Supplied" section, list all reagents as user-supplied.
- **Serological volumes** (> 5 mL per step): note in the item description that a serological pipette
  or reagent reservoir + multichannel is appropriate — don't count these as standard tip boxes.
