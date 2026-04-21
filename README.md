# Consumable Counter — Claude Cowork Skill

A skill for [Claude Cowork](https://claude.ai) that reads any lab protocol PDF and generates a formatted Excel consumable list automatically.

## What it does

Upload a protocol PDF (kit IFU, assay guide, SOP) + tell it your sample count → it outputs a ready-to-use `.xlsx` consumable list with:

- **Tip counts** broken down by size (0.1–2 µL, 0.5–10 µL, 2–20 µL, 20–200 µL, 100–1000 µL), rounded up to full racks
- **Reagent volumes** with 5% overage, rounded to clean numbers
- **Plasticware & equipment** list
- **Adaptive sections** — only shows sections relevant to the protocol (skips kit-reagents section for generic SOPs, etc.)

Works for any molecular biology, genomics, or cell biology protocol.

## Example output

Built and tested with:
- Illumina Infinium HTS Assay (Manual Protocol #1504) — 48 samples, 2 BeadChips
- Beckman Coulter GenFind V3 Blood & Cell DNA Isolation Kit (C36038) — 48 samples

## Installation

1. Download `consumable-counter.skill`
2. Open Claude Cowork
3. Go to **Plugins → Install from file**
4. Select `consumable-counter.skill`

## Usage

Just upload your protocol PDF and say something like:

> "Make a consumable list for 96 samples"
> "What do I need for 48 samples using this protocol?"
> "Count the tips for this assay guide"

## Tip size rules

| Volume per dispense | Tip assigned |
|---|---|
| ≤ 2 µL | 0.1–2 µL tips |
| 2.1 – 10 µL | 0.5–10 µL tips |
| 10.1 – 20 µL | 2–20 µL tips |
| 20.1 – 200 µL | 20–200 µL tips |
| 200.1 – 1000 µL | 100–1000 µL tips |
| > 1000 µL | Split into multiple 100–1000 µL dispenses |

Boundary rule: exact boundary volumes go to the smaller tip (e.g., 20 µL → 2–20 µL). Tip reuse within the same well/step is accounted for — multiple sub-aspirations from the same well count as one tip change.

## License

MIT
