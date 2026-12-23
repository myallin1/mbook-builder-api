# MBook Final Production Acceptance Evidence

Date: 2026-12-23
Scope: one Simple Mode job with multiple Excel + PDF files (code-complete candidate)
Status: **NOT PRODUCTION-SIGNED-OFF — real DeepSeek run and mobile E2E pending**

## 1. Package artifacts

- Golden fixture package: `mbook_api/benchmarks/fixtures/`
  - `proj_alpha.xlsx`, `proj_beta.xlsx`, `alpha_doc.pdf`, `beta_doc.pdf`, `broken_scan.pdf`
  - `instruction.txt`, `expected.json`
- Acceptance package: `mbook_api/benchmarks/PRODUCTION_ACCEPTANCE_PACKAGE.md`
- Mobile one-page checklist: `mbook_api/benchmarks/MOBILE_ACCEPTANCE_CHECKLIST.md`
- Benchmark harness: `mbook_api/benchmarks/mbook_benchmark.py`
- Reports: `mbook_api/benchmarks/reports/mbook_benchmark_report.md` / `.json`
- Output artifact: `mbook_api/benchmarks/reports/mbook_benchmark_output.xlsx`

## 2. Code evidence (latest changes)

- Batch edits now require `target_file`, `sheet`, `cell`, `source_page` and non-empty
  `evidence`; wrong-project, ambiguous, conflicting, merged non-anchor, formula-overwrite
  and unsafe values are rejected. Original uploads are never modified.
- Output workbook always contains `Summary`, `Sources`, `Audit & Review`, provenance
  `Source File`/`Source Page` columns, warnings and conflict rows.
- Output filename is `DRAFT_MultiProject_*.xlsx`; DRAFT UI/backend wording is
  `AI output generated — review required` (Tamil: `AI output உருவானது — சரிபார்ப்பு தேவை`);
  batch never auto-labels `VERIFIED`.
- Safe formula recalculation after save with fallback to the original formula-preserved
  workbook; `Recalculated=True` on live Built-in batch with cached `D2=10500`.
- Commits pushed to `myallin1/mbook-builder-api` main:
  `2df2f34` (recalc + DRAFT wording + SW v14), `8746dee` (edit evidence policy + package),
  `a79423e` (fixture binaries).
  Live Render was verified on `2df2f34` (health ok, CORS OPTIONS 200, Built-in batch with
  `Summary`, `Sources`, `Audit & Review`, `recalculated=True`); latest strict-edit commit
  `a79423e` is pushed and awaiting manual Render deploy/verification.

## 3. Test evidence

Full local suite (final run):

```
python -m unittest test_app test_reconcile test_pdf_excel_edit \
  test_provider_discovery test_multisheet_reference test_multi_file_batch
Ran 80 tests in 117.044s
OK
```

- `test_multi_file_batch` now has 12 tests (including `null/empty` clear, source index,
  provenance/conflicts, partial failure, formula recalc fallback, required edit evidence).
- JS checks: `node --check` PASS for `app.js`, `sw.js`, Android `direct-book.js`.
- Python compile PASS for `server.py`, `multi_file_batch.py`, benchmark script.
- Log: `%TEMP%\mbook_final_acceptance_tests.log`.

## 4. Benchmark evidence (mocked dry-run only)

Command: `python benchmarks\mbook_benchmark.py --mode mocked --iterations 3 --export-fixtures benchmarks\fixtures`

| Item | Result |
|---|---|
| Status | **MOCKED** (not REAL_PASS) |
| Score / rank | **100.0 / 100 — A** (mocked dry-run) |
| Production ready | **False** — real DeepSeek gate not executed |
| Formula accuracy | **7/7 = 100%** (formula text + cached values) |
| Categories | Extraction 25/25, Excel preservation 15/15, Instruction 15/15, New formulas 20/20, Mapping 15/15, Provenance/conflict/recovery 10/10 |
| Hard gates | wrong mapping PASS, silent data loss PASS, silent conflict resolution PASS, unauthorized formula changes PASS, API-key leakage PASS |
| Test cases | 1 PASS, 2 PASS, 3 MOCKED_PROXY_ONLY (real Tamil/Tanglish understanding not proven), 4 PASS, 5 PASS, 6 PASS, 7 PASS, 8 PASS |
| Output workbook | `DRAFT_MultiProject_*.xlsx`; sheets `Summary, proj_alpha - Estimate, proj_beta - Estimate, Alpha Source, Beta Source, broken_scan (Unreadable file), Sources, Audit & Review` |
| Edits / conflicts / warnings | applied 6, rejected 3, conflicts 1 (`C2` 110 vs 120 rejected, original 100 kept), warning `broken_scan.pdf` |
| Latency (separate) | request p50 ~6365 ms / p95 ~8209 ms; mocked provider p50 ~0.9 ms / p95 ~4 ms (includes local recalc engine) |
| Key safety | real key requested/used/persisted = false/false/false; sentinel leak = false |

`--mode real` probe returns `status=BLOCKED`, `production_ready=False`; no real API key is
read, requested, printed or persisted.

## 5. Live / cloud / device evidence

- Render: `GET /api/v1/health` -> `status=ok`, `auth_required=false`, `rate_limit_per_min=60`;
  `OPTIONS /api/v1/simple-process` -> HTTP 200 with provider/key headers; Built-in multi-batch
  (2 xlsx + 2 pdf) -> HTTP 200, `recalculated=True`, `Sources` + `Audit & Review`, formula
  `=B2*C2` preserved, cached value present.
- Firebase: `sw.js` live `mbook-pwa-v14`; `app.js` live/local SHA256 match; DRAFT wording live.
- Android M33: previously installed `com.hussain.mbook_builder_app` `versionCode=9` /
  `versionName=1.0.4`; currently `adb devices` lists no device, so no fresh install or E2E
  was performed in this stage. No user data was modified/deleted.

## 6. Sign-off gates

| Gate | Status |
|---|---|
| Code-level pipeline + tests | PASS (80/80) |
| Mocked benchmark harness | PASS (MOCKED, 100/100) |
| Live Built-in Render/Firebase | PASS (on `2df2f34`) |
| Real DeepSeek multi-file run (`REAL_PASS`) | PENDING / BLOCKED |
| Mobile M33 E2E (checklist 5 items) | PENDING / BLOCKED (device not connected) |
| Human/business verification of DRAFT workbook | PENDING |
| Final production sign-off | **NO — pending real DeepSeek + M33 E2E + human verification** |

Do not mark VERIFIED or claim production acceptance until those gates pass.
