# MBook Mobile Live Acceptance Checklist (one page)

Device: ____________________  App version: 1.0.4+9 (versionCode 9)  Tester: ____________________  Date: ______________

Setup:
- Unlock the phone, connect same Wi-Fi / ADB; install only with `adb install -r --no-streaming` (preserve app data).
- Open MBook Simple Mode; select your provider (DeepSeek Flash or Gemini) and use the key already saved in Settings.
- Never paste/print API keys in chat, logs, screenshots or reports.
- Use the golden fixture files from `mbook_api/benchmarks/fixtures/`:
  `proj_alpha.xlsx`, `proj_beta.xlsx`, `alpha_doc.pdf`, `beta_doc.pdf`, `broken_scan.pdf`.
- Use the instruction in `fixtures/instruction.txt`.

| # | Check | Steps | Expected result | Pass/Fail | Notes |
|---:|---|---|---|---|---|
| 1 | 2 PDF + 2 Excel in one job | Attach all 5 fixture files to one Simple Mode job | All chips appear (up to 20 files); multi-project batch hint; one Send; one output `DRAFT_MultiProject_*.xlsx` | | |
| 2 | Tamil/Tanglish instruction understood | Paste fixture instruction (Tamil/Tanglish) and Send | Alpha/Beta values updated as requested; conflict reported (C2 not auto-selected); Tamil/Tanglish response/status clear | | |
| 3 | Existing formulas preserved | Open output workbook; inspect `proj_alpha - Estimate` and `proj_beta - Estimate` | `D2 =B2*C2`, `D3 =B3*C3` unchanged in both copies; existing merge/print layout intact | | |
| 4 | New formula only in correct sheet/cell | Inspect formula cells | Alpha `E2 =C2*0.05`, `F2 =D2+E2`; Beta `E2 =C2*0.02`; no other cells overwritten; C2 alpha stays 100 | | |
| 5 | Workbook totals + Audit & Review | Open/download/share saved workbook; check sheets and totals | Sheets include `Summary`, `Sources`, `Audit & Review`; cached totals Alpha 1200 / 1000 / 5 / 1205 and Beta 875 / 1200 / 0.7; conflict row for C2 (110 vs 120); `broken_scan.pdf` warning + note sheet; badge says review required, not VERIFIED | | |

Output naming check: `DRAFT_MultiProject_*.xlsx` and badge "AI output generated — review required"
(Tamil: "AI output உருவானது — சரிபார்ப்பு தேவை"). Do not mark VERIFIED until human verification.

Share / open check (only if applicable): Open, Save, Share and WhatsApp chooser accept the
same `DRAFT_MultiProject_*.xlsx`; original app data and user projects remain intact.

Final result: [ ] PASS  [ ] FAIL  [ ] BLOCKED  (attach screenshots / logcat without keys)
Signed off for production: [ ] NO — pending real DeepSeek run + this device E2E + human workbook review
