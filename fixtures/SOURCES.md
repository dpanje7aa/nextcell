# Test fixtures for `@app/calc-core`

Everything under `external/` was downloaded from the public sources below and is
treated as **untrusted data**: it is only parsed (zip/XML/CFB readers in
`packages/calc-core/src`), never opened in Excel, never executed (VBA source is
decompressed and read as text only). Scripts that read these files live in
`packages/calc-core/scripts` and `packages/calc-core/test`, never here.

Everything under `synthetic/` is **SYNTHETIC**: written by
`packages/calc-core/scripts/make-synthetic-fixtures.ts` from the specs in
`packages/calc-core/test/helpers/synthetic.ts`. Their "cached values" were
computed by hand in JavaScript, not by Excel, so they test our own pipeline
(reader, parity, root causes, VBA inventory, UDF shim) rather than Excel parity.
Regenerate with `pnpm --filter @app/calc-core exec tsx scripts/make-synthetic-fixtures.ts`.

Total size: about 3.4 MB.

## external/damodaran — real finance workbooks (the main parity gate)

Source: Aswath Damodaran, NYU Stern, spreadsheet page
<https://pages.stern.nyu.edu/~adamodar/New_Home_Page/spreadsh.htm>. Licence note:
no formal licence; the page states the spreadsheets are not copy protected and
users may modify them. Used here unmodified, only for local testing. All three
were saved by Microsoft Excel for Mac, use the 1904 date system and enable
iterative calculation (they contain circular references).

| File | URL |
|---|---|
| `damodaran/capstru.xlsx` | https://pages.stern.nyu.edu/~adamodar/pc/capstru.xlsx |
| `damodaran/fcffginzu.xlsx` | https://pages.stern.nyu.edu/~adamodar/pc/fcffginzu.xlsx |
| `damodaran/fcffsimpleginzu.xlsx` | https://pages.stern.nyu.edu/~adamodar/pc/fcffsimpleginzu.xlsx |

## external/apache-poi — Excel-saved test files from Apache POI

Source: Apache POI `test-data/spreadsheet`, licence **Apache-2.0**.
URL pattern: `https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/<file>`.
Every file kept reports `Application = Microsoft Excel` in `docProps/app.xml`
(POI-generated files were removed). `testNames.xlsm` is the real .xlsm whose
VBA function (`myFunc`, `myFunc2`) is used in cells.

| File | URL |
|---|---|
| `apache-poi/0-www-crossref-org.lib.rivier.edu_education-files_suffix-generator.xlsm` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/0-www-crossref-org.lib.rivier.edu_education-files_suffix-generator.xlsm |
| `apache-poi/45431.xlsm` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/45431.xlsm |
| `apache-poi/50755_workday_formula_example.xlsx` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/50755_workday_formula_example.xlsx |
| `apache-poi/57181.xlsm` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/57181.xlsm |
| `apache-poi/61495-test.xlsm` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/61495-test.xlsm |
| `apache-poi/62629_target.xlsm` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/62629_target.xlsm |
| `apache-poi/DataTableCities.xlsx` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/DataTableCities.xlsx |
| `apache-poi/evaluate_formula_with_structured_table_references.xlsx` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/evaluate_formula_with_structured_table_references.xlsx |
| `apache-poi/FormulaEvalTestData_Copy.xlsx` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/FormulaEvalTestData_Copy.xlsx |
| `apache-poi/FormulaSheetRange.xlsx` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/FormulaSheetRange.xlsx |
| `apache-poi/MatrixFormulaEvalTestData.xlsx` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/MatrixFormulaEvalTestData.xlsx |
| `apache-poi/mv-calculator-final-2-20-2013.xlsm` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/mv-calculator-final-2-20-2013.xlsm |
| `apache-poi/shared_formulas.xlsx` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/shared_formulas.xlsx |
| `apache-poi/SimpleMacro.xlsm` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/SimpleMacro.xlsm |
| `apache-poi/Tables.xlsx` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/Tables.xlsx |
| `apache-poi/testNames.xlsm` | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/testNames.xlsm |

## external/ironcalc — IronCalc's own test workbooks

Source: <https://github.com/ironcalc/IronCalc>, commit
`535bce3c9bba2ae7987b7cd709a1aeed2c7d8c7f`, licence **MIT OR Apache-2.0**.
URL of each file: `https://raw.githubusercontent.com/ironcalc/IronCalc/535bce3c9bba2ae7987b7cd709a1aeed2c7d8c7f/<upstream path>`.
Note: these are the engine's own regression files, so they are biased toward
passing; the Damodaran and POI workbooks are the real gate.

| Local file | Upstream path |
|---|---|
| `ironcalc/DATE_AND_TIME/DATE_excel_1904.xlsx` | `xlsx/tests/calc_tests/DATE_AND_TIME/DATE_excel_1904.xlsx` |
| `ironcalc/DATE_AND_TIME/EDATE.xlsx` | `xlsx/tests/calc_tests/DATE_AND_TIME/EDATE.xlsx` |
| `ironcalc/DATE_AND_TIME/EOMONTH.xlsx` | `xlsx/tests/calc_tests/DATE_AND_TIME/EOMONTH.xlsx` |
| `ironcalc/DATE_AND_TIME/NETWORKDAYS_NETWORKDAYS.INTL.xlsx` | `xlsx/tests/calc_tests/DATE_AND_TIME/NETWORKDAYS_NETWORKDAYS.INTL.xlsx` |
| `ironcalc/DATE_AND_TIME/NOW_TODAY.xlsx` | `xlsx/tests/calc_tests/DATE_AND_TIME/NOW_TODAY.xlsx` |
| `ironcalc/DATE_AND_TIME/YEARFRAC_DATEDIF.xlsx` | `xlsx/tests/calc_tests/DATE_AND_TIME/YEARFRAC_DATEDIF.xlsx` |
| `ironcalc/FINANCIAL/1682.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/1682.xlsx` |
| `ironcalc/FINANCIAL/ACCRINT_ACCRINTM.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/ACCRINT_ACCRINTM.xlsx` |
| `ironcalc/FINANCIAL/accrint_cases.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/accrint_cases.xlsx` |
| `ironcalc/FINANCIAL/ACCRINT_extended.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/ACCRINT_extended.xlsx` |
| `ironcalc/FINANCIAL/ACCRINT.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/ACCRINT.xlsx` |
| `ironcalc/FINANCIAL/ACCRINTM.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/ACCRINTM.xlsx` |
| `ironcalc/FINANCIAL/COUPDAYS.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/COUPDAYS.xlsx` |
| `ironcalc/FINANCIAL/CUMPRINC_CUMIPMT.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/CUMPRINC_CUMIPMT.xlsx` |
| `ironcalc/FINANCIAL/DB_DDB.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/DB_DDB.xlsx` |
| `ironcalc/FINANCIAL/DISC.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/DISC.xlsx` |
| `ironcalc/FINANCIAL/FV.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/FV.xlsx` |
| `ironcalc/FINANCIAL/FVSCHEDULE.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/FVSCHEDULE.xlsx` |
| `ironcalc/FINANCIAL/INTRATE.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/INTRATE.xlsx` |
| `ironcalc/FINANCIAL/IPMT_PPMT.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/IPMT_PPMT.xlsx` |
| `ironcalc/FINANCIAL/IRR.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/IRR.xlsx` |
| `ironcalc/FINANCIAL/ISPMT.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/ISPMT.xlsx` |
| `ironcalc/FINANCIAL/MIRR.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/MIRR.xlsx` |
| `ironcalc/FINANCIAL/NOMINAL_EFFECT.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/NOMINAL_EFFECT.xlsx` |
| `ironcalc/FINANCIAL/NPER.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/NPER.xlsx` |
| `ironcalc/FINANCIAL/NPV_issue_1838.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/NPV_issue_1838.xlsx` |
| `ironcalc/FINANCIAL/NPV.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/NPV.xlsx` |
| `ironcalc/FINANCIAL/PDURATION.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/PDURATION.xlsx` |
| `ironcalc/FINANCIAL/PMT_issue_1933.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/PMT_issue_1933.xlsx` |
| `ironcalc/FINANCIAL/PMT.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/PMT.xlsx` |
| `ironcalc/FINANCIAL/PRICE_YIELD.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/PRICE_YIELD.xlsx` |
| `ironcalc/FINANCIAL/PV.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/PV.xlsx` |
| `ironcalc/FINANCIAL/RATE_guess.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/RATE_guess.xlsx` |
| `ironcalc/FINANCIAL/RATE.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/RATE.xlsx` |
| `ironcalc/FINANCIAL/RRI.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/RRI.xlsx` |
| `ironcalc/FINANCIAL/SLN_SYD.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/SLN_SYD.xlsx` |
| `ironcalc/FINANCIAL/TBILLs.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/TBILLs.xlsx` |
| `ironcalc/FINANCIAL/XIRR.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/XIRR.xlsx` |
| `ironcalc/FINANCIAL/XNPV.xlsx` | `xlsx/tests/calc_tests/FINANCIAL/XNPV.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/ADDRESS.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/ADDRESS.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/CHOOSE.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/CHOOSE.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/CHOOSECOLS_CHOOSEROWS.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/CHOOSECOLS_CHOOSEROWS.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/DROP_TAKE.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/DROP_TAKE.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/EMPTY_OPTIONAL_ARGS.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/EMPTY_OPTIONAL_ARGS.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/EXPAND.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/EXPAND.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/FILTER_ERRORS.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/FILTER_ERRORS.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/HLOOKUP_VLOOKUP_issue_1762.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/HLOOKUP_VLOOKUP_issue_1762.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/HLOOKUP_VLOOKUP_issue_1912.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/HLOOKUP_VLOOKUP_issue_1912.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/HSTACK_VSTACK.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/HSTACK_VSTACK.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/HVLOOKUP.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/HVLOOKUP.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/INDEX.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/INDEX.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/INDIRECT.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/INDIRECT.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/LOOKUP_blank_value_issue_1909.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/LOOKUP_blank_value_issue_1909.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/MATCH_LOOKUP_arrays.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/MATCH_LOOKUP_arrays.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/MATCH_LOOKUP_issue_1414.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/MATCH_LOOKUP_issue_1414.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/MATCH_LOOKUP_issue_1917.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/MATCH_LOOKUP_issue_1917.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/MATCH.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/MATCH.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/named_ranges_issue_1586.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/named_ranges_issue_1586.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/range_operator_issue_1586.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/range_operator_issue_1586.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/ROW_COLUM.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/ROW_COLUM.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/SORT.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/SORT.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/TOCOL.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/TOCOL.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/TRANSPOSE.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/TRANSPOSE.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/TRIMRANGE.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/TRIMRANGE.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/WRAPCOLS_ROWS.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/WRAPCOLS_ROWS.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/XLOOKUP.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/XLOOKUP.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/XMATCH_arrays.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/XMATCH_arrays.xlsx` |
| `ironcalc/LOOKUP_AND_REFERENCE/XMATCH.xlsx` | `xlsx/tests/calc_tests/LOOKUP_AND_REFERENCE/XMATCH.xlsx` |
| `ironcalc/MATH/MMULT.xlsx` | `xlsx/tests/calc_tests/MATH_AND_TRIGONOMETRY/MMULT.xlsx` |
| `ironcalc/MATH/ROUND_ROUNDUP_ROUNDDOWN.xlsx` | `xlsx/tests/calc_tests/MATH_AND_TRIGONOMETRY/ROUND_ROUNDUP_ROUNDDOWN.xlsx` |
| `ironcalc/MATH/SUBTOTAL_AGGREGATE_LAMBDA_LET.xlsx` | `xlsx/tests/calc_tests/MATH_AND_TRIGONOMETRY/SUBTOTAL_AGGREGATE_LAMBDA_LET.xlsx` |
| `ironcalc/MATH/SUMIF_AVERAGE_IF.xlsx` | `xlsx/tests/calc_tests/MATH_AND_TRIGONOMETRY/SUMIF_AVERAGE_IF.xlsx` |
| `ironcalc/MATH/SUMIFS.xlsx` | `xlsx/tests/calc_tests/MATH_AND_TRIGONOMETRY/SUMIFS.xlsx` |
| `ironcalc/MATH/SUMPRODUCT.xlsx` | `xlsx/tests/calc_tests/MATH_AND_TRIGONOMETRY/SUMPRODUCT.xlsx` |
| `ironcalc/misc/defined_names.xlsx` | `xlsx/tests/calc_tests/defined_names.xlsx` |
| `ironcalc/misc/example.xlsx` | `xlsx/tests/example.xlsx` |
| `ironcalc/misc/logical.xlsx` | `xlsx/tests/calc_tests/logical.xlsx` |
| `ironcalc/misc/named_ranges.xlsx` | `xlsx/tests/calc_tests/named_ranges.xlsx` |
| `ironcalc/misc/Operators.xlsx` | `xlsx/tests/calc_tests/Operators.xlsx` |
| `ironcalc/misc/shared_formula_volatile.xlsx` | `xlsx/tests/shared_formula_volatile.xlsx` |
| `ironcalc/misc/simple_functions.xlsx` | `xlsx/tests/calc_tests/simple_functions.xlsx` |
| `ironcalc/STATISTICAL/AVERAGE.xlsx` | `xlsx/tests/calc_tests/STATISTICAL/AVERAGE.xlsx` |
| `ironcalc/STATISTICAL/CORREL_SLOPE_INTERCEPT_RSQ_STEYX.xlsx` | `xlsx/tests/calc_tests/STATISTICAL/CORREL_SLOPE_INTERCEPT_RSQ_STEYX.xlsx` |
| `ironcalc/STATISTICAL/COUNTIFS.xlsx` | `xlsx/tests/calc_tests/STATISTICAL/COUNTIFS.xlsx` |
| `ironcalc/STATISTICAL/COVARIANCE.xlsx` | `xlsx/tests/calc_tests/STATISTICAL/COVARIANCE.xlsx` |
| `ironcalc/STATISTICAL/PERCENTIL_QUARTIL.xlsx` | `xlsx/tests/calc_tests/STATISTICAL/PERCENTIL_QUARTIL.xlsx` |
| `ironcalc/STATISTICAL/STDEV.xlsx` | `xlsx/tests/calc_tests/STATISTICAL/STDEV.xlsx` |
| `ironcalc/templates/crossword.xlsx` | `xlsx/tests/templates/crossword.xlsx` |
| `ironcalc/templates/event_calendar.xlsx` | `xlsx/tests/templates/event_calendar.xlsx` |
| `ironcalc/templates/gantt_project_tracker.xlsx` | `xlsx/tests/templates/gantt_project_tracker.xlsx` |
| `ironcalc/templates/invoice.xlsx` | `xlsx/tests/templates/invoice.xlsx` |
| `ironcalc/templates/travel_expenses_tracker.xlsx` | `xlsx/tests/templates/travel_expenses_tracker.xlsx` |
| `ironcalc/templates/weekly_timesheet.xlsx` | `xlsx/tests/templates/weekly_timesheet.xlsx` |
| `ironcalc/templates/wordle.xlsx` | `xlsx/tests/templates/wordle.xlsx` |
| `ironcalc/templates/yearly_calendar.xlsx` | `xlsx/tests/templates/yearly_calendar.xlsx` |

## synthetic — SYNTHETIC, hand-built

| File | What it tests |
|---|---|
| `synthetic/synthetic-model.xlsx` | 4 sheets, cross-sheet formulas, shared formula, defined names, errors, PMT, VLOOKUP |
| `synthetic/synthetic-model-corrupt-formula-cache.xlsx` | same, with the cached value of `Calc!A2` deliberately wrong (1501 instead of 1500) |
| `synthetic/synthetic-model-corrupt-input.xlsx` | same, with input `Inputs!B3` changed after the cached values were computed |
| `synthetic/synthetic-statuses.xlsx` | one cell per parity status: volatile, external link, unsupported function, missing cache, mismatch |
| `synthetic/synthetic-udf.xlsm` | synthetic `vbaProject.bin` (MS-CFB + MS-OVBA, literal-only compression) with a UDF used in cells, action macros and external procedures (CreateObject, Declare'd DLL, file I/O) |
| `synthetic/synthetic-circular.xlsx` | circular reference with iterative calculation enabled |
