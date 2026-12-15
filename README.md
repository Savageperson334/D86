# D86 distillation worksheet

A small browser-first laboratory calculation prototype, with a future equivalent Excel/VBA implementation. The goal is numerical parity with the laboratory's existing LIMS, not a replacement method or a claim of ASTM compliance.

## Use

Open index.html in a browser with engine.js, corrections.js and report-graph.js in the same directory. No build, backend, account, or dependencies. The application is suitable for GitHub Pages (deployment settings must be enabled separately).

Version 0.3 supports manual corrected temperatures or automatic correction using locally entered instrument settings. Raw temperatures never flow directly into cut interpolation.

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
2. Obtain thermometer-specific adjustment tables, calibration equations, slopes, immersion and ambient-temperature constants, and the applicable IDs. Keep employer-specific values and identifiers outside this public repository unless approved for release.
3. Implement raw-to-corrected temperature functions separately from cut interpolation. Include intermediate values for traceability. Never substitute raw readings silently when corrections are unavailable.
4. Implement recovery, residue, loss, FBP and cracking formulas exactly as specified by LIMS. Current inputs are recorded only, not used to infer these results.
5. Build a de-identified golden fixture set comparing raw readings, corrections, cuts, and displayed results against actual LIMS output. Confirm handling of optional parameters, rounding, missing readings and out-of-range values.
6. Port the same calculation contract and fixtures to Excel/VBA. Keep matching input fields, outputs and units; no independently invented math. Aim for identical results and comparable layout.
7. Validate against the controlled SOP and method revision before operational use. Annex A4 measurement requirements and lab-specific cut conventions must not be conflated.

## Files

- index.html: browser worksheet, chart, synthetic demo, local JSON export.
- engine.js: pure corrected-temperature cut calculations, isolated from UI.
- engine.test.js: dependency-free synthetic fixtures; run with Node using `node engine.test.js`.

No sample records, company-specific MAP IDs, or proprietary thermometer data are included. The workbook is not implemented yet.

## Compact report graph (0.2)

Expand Compact report graph below the interactive chart. Export a white-background monochrome SVG (360 × 220 layout) or a 3× PNG (1080 × 660 pixels). The report renderer uses the same corrected readings and cumulative cutoff results as the worksheet; it never uses raw temperatures. Missing points break the line, and invalid curves suppress cut markers. Empty runs cannot be exported. Sample identifiers are excluded.

For future JasperReports work, retain PNG as the raster interchange option and SVG as the vector source. The actual report image expression, dimensions, data source and renderer support depend on the deployed JasperReports version and configuration. No JasperReports template or LIMS integration is implemented. The same visual specification can be reproduced in the eventual Excel/VBA tool.

## Temperature correction core (staged)

`corrections.js` implements pressure correction followed by a configurable thermometer-group correction. Input pressure and thermometer ID are the calculated LIMS values, not assumed raw readings. The pressure-corrected temperature is `raw + 0.0009 * (101.3 - pressure) * (273 + raw)`. When the rounded thermometer ID equals the configured correction group, subtract `slope * (pressureCorrected - timm) * (pressureCorrected - tamb)`. Missing/zero raw readings return null. The correction constants must be supplied explicitly; room temperature is not substituted for the constant tamb. The browser supports both manually entered corrected temperatures and automatic correction with locally entered constants. No intermediate rounding is applied. The same calculation is assigned to IBP, all recovered-volume points, dry point, FBP and cracked temperature in the reference method; shared constant assignments and exact reporting rounding still require verification. Run `node corrections.test.js` for synthetic regression fixtures. No actual calibration constants or sample records are stored.

## Automatic corrections (0.3)

Choose Automatic correction, enter calculated pressure and thermometer ID, then open Local thermometer correction settings and supply the correction group and constants. Enter raw temperatures; corrected values are read-only and automatically calculated. Missing required settings block the derived outputs and graph export rather than falling back to raw temperatures. Switching correction mode clears the corrected column to prevent mixing results. The current prototype assumes a single set of correction constants across all temperature points. Actual calibration settings remain outside the repository. JSON exports in automatic mode contain the settings used for traceability; keep such exports private when they contain internal configuration or sample data.
