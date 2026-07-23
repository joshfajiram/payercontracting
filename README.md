# Payer Contracting Letter Automation

Generates a payer rate-negotiation letter (.docx) for a practice from its
**Payer CPT Report for Recontracting** workbook. The letter text follows the
approved sample letter almost verbatim; the numbers (average reimbursement by
CPT, quality measure rates, patient-experience scores, patient counts, payer
mix, payer rank) are computed from the workbook, and the practice narrative
(founding year, market, contact info, the ask %) comes from a small JSON
config.

Runs on plain Python 3.8+ — **no packages to install** (`.xlsx` and `.docx`
are read/written with the standard library).

## Quick start

```bash
python3 generate_letter.py \
    --excel "Palmetto_Family_Medicine__Payer_CPT_Report_for_Recontracting_as_of_7.15.2026.xlsx" \
    --payer "BCBS SC" \
    --config configs/palmetto_family_medicine.json \
    --out output/palmetto_bcbs_sc_letter.docx
```

- `--payer` is matched (case/punctuation-insensitive) against the
  `ins reporting category` column on the Activity tab, so "BCBS SC",
  "bcbs-sc", and "BCBSSC" all resolve to `BCBS-SC`. Ambiguous or unknown
  names fail with the list of available categories.
- Alongside the letter, a `*_summary.json` is written with every computed
  number (per-CPT units/paid/average, patient counts, payer mix, rank) so the
  figures in the letter can be audited.
- Any config field left `null` renders as a **yellow-highlighted
  `[PLACEHOLDER]`** in the letter and is listed in the console output, so an
  unfinished letter is impossible to mistake for a finished one.

## What the workbook must contain

| Sheet (matched by name) | Used for |
|---|---|
| `ACTIVITY - *` | Raw claim lines: `procedure`, `ins reporting category`, `patient id`, `type` (CHARGE/PAYMENT/ADJUSTMENT), `#chg`, `netpmt`. Drives the CPT reimbursement table, patient counts, payer mix, and payer rank. |
| `QUALITY DATA` | Quality measure current rates (`C01-…` style rows), and the patient-experience survey block (`Category | question | Score | Target`). |

Average reimbursement per CPT = (−sum of `netpmt` on PAYMENT lines) ÷ (sum of
`#chg` on CHARGE lines), per procedure code, filtered to the chosen payer.

## Per-practice inputs (the JSON config)

Everything the workbook *cannot* tell us must be supplied in
`configs/<practice>.json` (copy `configs/practice_config.template.json`):

| Field | Example (from sample letter) |
|---|---|
| `practice_name` / `practice_short_name` | Family First Medical Clinic |
| `specialty_description` | "Family Medicine group comprised of multiple dedicated providers" |
| `founding_year` | 2015 |
| `market_area` | Myrtle Beach |
| `years_since_last_increase` | five |
| `cost_increase_pct` | 15 |
| `requested_increase_pct` | 12 — **the negotiation ask, a business decision** |
| `contact_name` / `contact_title` / `contact_phone` / `contact_email` | signer block |
| `letter_date` | defaults to today |
| `data_period_label` | e.g. "2025–2026" — the Activity tab has **no dates**, so the period the extract covers must be stated |
| `payers.<category>.display_name` / `.short_name` | "BlueCross BlueShield of South Carolina" / "BCBS" |

## Annual reference data

`reference/ma_star_thresholds.json` holds the CMS Star Rating cut points and
measure weights used in the quality table. CMS revises these every year —
update the file from the CMS Star Ratings Technical Notes each cycle. Where
the lower (2/3-star) cut points are missing and a measure scores below the
4-star threshold, its rating shows `[TBD]`.

## Known caveats

- The "patient count" figures on the workbook's summary tab are claim-line
  volumes, not distinct patients. The letter uses **distinct patient IDs**
  from the Activity tab (auditable in the run summary JSON); volume share is
  also reported there.
- The sample letter's savings claim ("likely in the millions of dollars") is
  kept verbatim as a qualitative statement — review it for plausibility for
  each practice.
- The sample letter used the practice's letterhead/logo in the header; the
  generated letter is plain. Paste it onto letterhead, or add a logo to the
  generator if needed.
