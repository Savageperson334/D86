# D86 distillation worksheet

## Release candidate 0.8 — browser and Excel

- **Offline HTML:** download [D86.html](D86.html) and open it locally in a browser. It bundles all the calculation modules and graph renderer; no server required. Alternatively, serve index.html and its four JS dependencies.
- **Excel:** import [D86Worksheet.bas](excel/D86Worksheet.bas) into a macro-enabled workbook and run D86Build. See [installation and test instructions](excel/README.md). This builds the worksheet, not a precompiled XLSM file.
- Automatic temperature correction is the default; enter calculated thermometer ID, barometric pressure, raw temperatures and endpoints.
- Use the reference run to compare with the supplied LIMS sample. The completed workflow derives observed loss from measured recovery and residue; cracked runs suppress residue/loss.
- Unknown cuts display blank (zero remains an internal sentinel in the JS engine). Reported temperature is separate from full-precision corrected temperature.
- HTML supports paste entry, keyboard navigation, compact SVG/PNG export, copyable results and JSON. Excel supports native formula-driven results, reference/clear controls and compact chart PNG export. Graphs and formulas are equivalent in intent, not pixel-identical.
- Validation: all four JavaScript test suites passed, plus simulated DOM interaction checks for reference run, report rounding, completed loss, missing pressure, clear and manual paste. Desktop Excel/VBA compile/self-test, real browser rendering/download, nonzero-loss LIMS comparison and reporting policy still require workstation validation. IIF export remains blocked on a known-good file; no guessed import format.
- To rebuild the standalone HTML after editing any module or index.html, run `node bundle.js`.

The detailed development history and equations follow.

A small browser-first laboratory calculation prototype, with a future equivalent Excel/VBA implementation. The goal is numerical parity with the laboratory's existing LIMS, not a replacement method or a claim of ASTM compliance.

## Use

Open index.html in a browser with engine.js, corrections.js, recovery.js and report-graph.js in the same directory. No build, backend, account, or dependencies. The application is suitable for GitHub Pages (deployment settings must be enabled separately).

Version 0.8 defaults to automatic correction with the verified D86 3C reference profile. Manual corrected-temperature entry remains available. Raw temperatures never flow directly into cut interpolation.

## Calculation contract

- Fixed 100 mL charge and recovered-volume points: optional IBP at 0 mL, then 5–100 mL in 5 mL increments.
- Zero or blank temperature means unmeasured under the intended laboratory convention.
- Find the first measured corrected temperature at or above each cutoff; linearly interpolate between consecutive valid volume points. Exact matches use the measured volume. A measured IBP at or above the cutoff implies zero cumulative recovered volume at that cutoff.
- Report Naphtha = V200, Kerosene = V275 − V200, Light Gas Oil = V350 − V275, with V expressed as a fraction. The last expression is equivalent to V350 − Naphtha − Kerosene when all preceding cuts are known.
- Do not extrapolate to FBP, cracked temperature or cracked volume. A cutoff not reached, or a dependent cut with an unknown preceding boundary, returns zero with a distinct diagnostic status. This is a laboratory convention, not proof of zero material.
- Prototype guards reject internal missing readings and descending corrected curves. Exact LIMS handling of unusual curves is not established; these guards are deliberate conservative choices and need reconciliation against controlled reference cases.
- Preserve full internal precision; display fraction to three decimals and percentage to one decimal provisionally. Final rounding and intermediate rounding need to match LIMS.

## Correction and parity roadmap

1. Obtain the exact existing LIMS calculation expressions, execution order, pressure units, rounding and zero/blank behavior for each temperature type.
2. Obtain thermometer-specific adjustment tables, calibration equations, slopes, immersion and ambient-temperature constants, and the applicable IDs. The supplied reference correction profile is approved for inclusion; keep actual sample identifiers out of numerical test fixtures.
3. Implement raw-to-corrected temperature functions separately from cut interpolation. Include intermediate values for traceability. Never substitute raw readings silently when corrections are unavailable.
4. Recovery and loss equations are implemented. Confirm their parameter assignments and the residue conversion; validate dry point, FBP and cracking correction settings.
5. Build a de-identified golden fixture set comparing raw readings, corrections, cuts, and displayed results against actual LIMS output. Confirm handling of optional parameters, rounding, missing readings and out-of-range values.
6. Port the same calculation contract and fixtures to Excel/VBA. Keep matching input fields, outputs and units; no independently invented math. Aim for identical results and comparable layout.
7. Validate against the controlled SOP and method revision before operational use. Annex A4 measurement requirements and lab-specific cut conventions must not be conflated.

## Files

- index.html: browser worksheet, chart, synthetic demo, local JSON export.
- engine.js: pure corrected-temperature cut calculations, isolated from UI.
- engine.test.js: dependency-free synthetic fixtures; run with Node using `node engine.test.js`.

No identifiable sample records are included. The Excel worksheet builder is available in excel/D86Worksheet.bas.

## Compact report graph (0.2)

Expand Compact report graph below the interactive chart. Export a white-background monochrome SVG (360 × 220 layout) or a 3× PNG (1080 × 660 pixels). The report renderer uses the same corrected readings and cumulative cutoff results as the worksheet; it never uses raw temperatures. Missing points break the line, and invalid curves suppress cut markers. Empty runs cannot be exported. Sample identifiers are excluded.

For future JasperReports work, retain PNG as the raster interchange option and SVG as the vector source. The actual report image expression, dimensions, data source and renderer support depend on the deployed JasperReports version and configuration. No JasperReports template or LIMS integration is implemented. The same visual specification can be reproduced in the eventual Excel/VBA tool.

## Temperature correction core (staged)

`corrections.js` implements pressure correction followed by a configurable thermometer-group correction. Input pressure and thermometer ID are the calculated LIMS values, not assumed raw readings. The pressure-corrected temperature is `raw + 0.0009 * (101.3 - pressure) * (273 + raw)`. When the rounded thermometer ID equals the configured correction group, subtract `slope * (pressureCorrected - timm) * (pressureCorrected - tamb)`. Missing/zero raw readings return null. The reference constants are preloaded but may be overridden explicitly; room temperature is not substituted for the constant tamb. The browser supports both manually entered corrected temperatures and automatic correction with locally entered constants. No intermediate rounding is applied. The same calculation is assigned to IBP, all recovered-volume points, dry point, FBP and cracked temperature in the reference method; shared constant assignments and exact reporting rounding still require verification. Run `node corrections.test.js` for synthetic regression fixtures. The reference calibration constants and a de-identified numerical regression fixture are included.

## Automatic corrections (0.3)

Automatic correction is selected by default. Enter calculated pressure and thermometer ID; Local thermometer correction settings shows the preloaded group and constants. Enter raw temperatures; corrected values are read-only and automatically calculated. Missing required settings block the derived outputs and graph export rather than falling back to raw temperatures. Switching correction mode clears the corrected column to prevent mixing results. The current prototype assumes a single set of correction constants across all temperature points. The approved reference profile is included; edited settings remain local. JSON exports in automatic mode contain the settings used for traceability; keep such exports private when they contain internal configuration or sample data.

## Reference D86 3C profile (0.4)

| Parameter | Value |
|---|---:|
| Rounded thermometer group | 76 |
| Slope | 0.0001955 |
| Timm (°C) | 76.0 |
| Tamb (°C) | 33.0 |

Reference regression: raw 45.0 °C, pressure 92.2 kPa, calculated thermometer ID 76.251, pressure-corrected 47.60442 °C, fully corrected 47.68549404089863 °C, reported 48 °C. The unrounded corrected value is used in cuts. The profile is assumed shared across all 24 temperature analytes pending confirmation of their parameter assignments.

Pending: confirmation of recovery/loss parameter assignments and units, Base Type, thermometer ID Reading + Constant and IIF import format. Do not infer missing equations or the IIF record structure from their names. The IIF exporter will need a known-good example, raw/calculated field mapping and zero/blank conventions before implementation.

## Recovery and loss (0.5)

Registry equations:

- Corrected Recovery: `IF(L=0, RT, RT+(L-LC))`
- Loss volume %: `IF(L=0,"",0.5+((L*100-0.5)/(1+(101.3-P)/8.00)))`
- Loss volume fraction: `IF(L=0,"",(0.5+((L*100-0.5)/(1+(101.3-P)/8.00)))/100)`

The tool accepts observed recovery, residue and loss in mL for the fixed 100 mL charge. It converts the inputs to volume fractions, computes both loss outputs, then computes corrected recovery with LC set to corrected loss fraction. A supplied Recovered Result Details screenshot confirms RT and L are Reading parameters, LC is the Calculated Value of Distillation Loss, and V is an unused sample-volume parameter. The loss equation itself uses L*100, consistent with a fractional input; a nonzero-loss LIMS reference remains needed. As of 0.7, observed loss is derived from measured recovery and residue only when the run has FBP and did not crack. Explicit zero loss produces blank loss outputs and unchanged recovery. Residue preserves the observed reading but returns a blank calculated result when the reading is zero, matching the reference sample. A completed run rejects measured recovery plus residue above 100 mL; cracked runs do not require a volume balance. No rounded intermediate values are used. Guards for invalid physical inputs and singular pressure are prototype choices. Run `node recovery.test.js` for numerical regression fixtures.

Other supplied registry equations, not yet wired into the worksheet:

- D86 Density Check: `IF(C1>0.1,C1,C2)`; confirm both density parameter references.
- D86 204 Distillation Recovery: `IF(C1<2,"<2",((C1/C2)/(C3/C4))*100)`; separate mass/density-based calculation; confirm parameter assignments before integrating.

## Cracked-run LIMS reference (0.6)

Run `node lims-reference.test.js` to check a complete de-identified reference curve against the supplied LIMS calculated values. All 16 measured curve temperatures and the cracked temperature match within 1e-9 °C. Unmeasured temperatures remain blank. Calculated thermometer ID is 76.251 (entered ID 76.25); exact Reading + Constant configuration remains to be confirmed. Observed recovery is 80 mL, residue and loss readings zero; recovery remains 0.800 and the calculated residue and loss are blank. No loss is inferred from the unaccounted 20 mL on this cracked run. Naphtha and kerosene from interpolation are 0.6236359319757244 and 0.11701002778450487; historical manual results are 0.620 and 0.120, consistent with whole-mL rounding. Light gas oil cutoff was not reached: the engine returns zero with a not_reached status, whereas the historical LIMS calculated result is blank. Final output rounding and blank policies still need reconciliation. The fixture checks the calculation modules, not browser rendering.

## Recovery workflow (0.7)

Confirmed laboratory practice: if cracked, measure recovery only. Residue and loss are not measured; their calculated outputs and observed values are blank, while zero placeholders for the eventual LIMS import are kept separately. Recovery is unchanged. If a run has FBP and has not cracked, measure recovery and residue, derive observed loss as 1 − recovery fraction − residue fraction, then apply the existing pressure loss correction and corrected recovery equation. A measured zero residue must be explicitly entered. Missing FBP or missing measurements leave loss undetermined. Cracking takes precedence if both endpoints are present; conflicting endpoint inputs generate a warning. The fixed 100 mL charge remains in effect. IIF format is still pending. The full reference fixture now checks this workflow rather than treating cracked residue or loss as measurements. Synthetic completed-run tests verify the math, not yet parity with a nonzero-loss LIMS run.
