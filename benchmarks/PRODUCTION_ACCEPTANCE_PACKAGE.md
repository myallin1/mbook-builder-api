# MBook Multi-File Production Acceptance Package

Status: **code-complete candidate; production sign-off pending real DeepSeek run and mobile E2E.**
No real API key is requested, stored, printed or persisted by this package.

## 1. One-job golden synthetic fixture

Fixture directory: `mbook_api/benchmarks/fixtures/`

| File | Type | Golden content |
|---|---|---|
| `proj_alpha.xlsx` | Excel | Sheet `Estimate`: Item/Qty/Rate/Amount/Rate5%/Total; formulas `D2 =B2*C2`, `D3 =B3*C3`; merged `A5:D5`; print area `A1:F5` |
| `proj_beta.xlsx` | Excel | Sheet `Estimate`: Item/Qty/Rate/Amount/Contingency; formulas `D2 =B2*C2`, `D3 =B3*C3`; print area `A1:E3` |
| `alpha_doc.pdf` | PDF, 2 pages | Page 1: Project Alpha Earthwork Quantity 12 Rate 110; page 2: Project Beta Plaster Quantity 25 |
| `beta_doc.pdf` | PDF, 1 page | Project Beta Plaster Rate 35; Project Alpha Earthwork Rate 120 (intentional conflict source) |
| `broken_scan.pdf` | intentionally unreadable PDF | Must become a note sheet + warning; other files must continue |
| `instruction.txt` | instruction fixture | Exact Tamil/Tanglish instruction + instruction format |
| `expected.json` | expected manifest | Expected sheets, rows, edits, conflict, formulas, totals, warnings, hard gates |

All five files are attached in **one job**.

### Expected workbook

Sheets:
`Summary`, `proj_alpha - Estimate`, `proj_beta - Estimate`, `Alpha Source`, `Beta Source`,
`broken_scan (Unreadable file)`, `Sources`, `Audit & Review`.

Expected extracted rows (provenance columns included):

| Sheet | Item | Qty | Rate | Source File | Source Page |
|---|---|---:|---:|---|---:|
| Alpha Source | Earthwork | 12 | 110 | alpha_doc.pdf | 1 |
| Beta Source | Plaster | 25 | 35 | beta_doc.pdf | 1 |

Expected valid edits (all require target_file + sheet + cell + source_page + evidence):

| Target sheet | Cell | Value |
|---|---|---:|
| proj_alpha - Estimate | B2 | 12 |
| proj_alpha - Estimate | E2 | `=C2*0.05` |
| proj_alpha - Estimate | F2 | `=D2+E2` |
| proj_beta - Estimate | B2 | 25 |
| proj_beta - Estimate | C2 | 35 |
| proj_beta - Estimate | E2 | `=C2*0.02` |

Expected conflict:
- `proj_alpha.xlsx` `Estimate!C2`: alpha source proposes **110**, beta source proposes **120**.
- Both conflicting edits rejected; original **100** retained; conflict row in `Audit & Review`.

Expected rejected edit:
- `proj_alpha - Estimate D2 = 999` — existing formula protection; `D2` stays `=B2*C2`.

Expected formula cells and cached totals after safe recalculation:

| Sheet | Cell | Formula | Cached |
|---|---|---|---:|
| proj_alpha - Estimate | D2 | `=B2*C2` | 1200 |
| proj_alpha - Estimate | D3 | `=B3*C3` | 1000 |
| proj_alpha - Estimate | E2 | `=C2*0.05` | 5 |
| proj_alpha - Estimate | F2 | `=D2+E2` | 1205 |
| proj_beta - Estimate | D2 | `=B2*C2` | 875 |
| proj_beta - Estimate | D3 | `=B3*C3` | 1200 |
| proj_beta - Estimate | E2 | `=C2*0.02` | 0.7 |

Expected warnings: `broken_scan.pdf` unreadable; batch continues and other files remain intact.
Expected verification: **`DRAFT / review required`** (`DRAFT_MultiProject_*.xlsx`); never auto `VERIFIED`.

## 2. Exact instruction format for percentage/formula changes

Use explicit project/file + sheet + A1 cell + formula/value instructions:

- Formula/percentage example: `proj_alpha.xlsx Estimate E2 =C2*0.05`
- State: `existing formulas maathaadha` / `preserve existing formulas`
- Disagreement example: `C2 rate rendu PDF-la vera vera irundha conflict report pannu; auto select pannaadha`
- Supported languages: Tamil, Tanglish, English
- Every applied edit must carry: `target_file`, `sheet`, `cell`, `value`, `source_file`,
  `source_page` (1-based page for PDF/image sources), `evidence` (exact visible text) and `reason`.

The fixture instruction is in `fixtures/instruction.txt` and `fixtures/expected.json`.

## 3. Edit evidence and rejection contract

The batch validator rejects (without guessing):
- missing `target_file` / `sheet` / `cell` / `source_page` / `evidence`
- wrong or ambiguous project/file/sheet mapping
- existing formula overwrite with a plain value
- merged non-anchor target cells
- conflicting values from multiple sources (all rejected, conflict listed in `Audit & Review`)
- unsafe/code-like values or disallowed formulas

Original uploaded files are never modified; output is written to a new workbook.

## 4. Output workbook contract

Every multi-file batch workbook includes:
- `Summary` (input files, output sheets, EN/TA summaries, warnings, unresolved)
- copied Excel sheets with formulas, merged ranges, print areas, formatting
- project/source extraction sheets with `Source File` + `Source Page` provenance
- `Sources` (file IDs, source metadata, Excel workbook index, PDF/image index, reviewed pages)
- `Audit & Review` (verification label, audit checks, applied/rejected edits, conflicts, warnings)
- output filename `DRAFT_MultiProject_<timestamp>.xlsx` until human verification

## 5. Hard gates / benchmark command

No production sign-off unless all pass:
- wrong project mapping: none
- silent data loss: none
- silent conflict resolution: none
- unauthorized formula changes: none
- API key leakage: none
- real DeepSeek run: must pass (not yet executed)

Run mocked dry-run and export fixtures:

```powershell
cd "C:\Projects\Hussain Project\mbook_api"
python benchmarks\mbook_benchmark.py --mode mocked --iterations 3 --export-fixtures benchmarks\fixtures
```

Reports: `benchmarks/reports/mbook_benchmark_report.md`, `mbook_benchmark_report.json`,
`mbook_benchmark_output.xlsx`.
Real DeepSeek mode is a separate acceptance stage and is currently reported `BLOCKED`.

Mobile live testing checklist: `mbook_api/benchmarks/MOBILE_ACCEPTANCE_CHECKLIST.md`.
