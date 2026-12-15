# Excel/VBA edition — release candidate 0.8

The VBA module builds a native Excel worksheet with the same calculation contract as the browser edition. No add-ins, internet access or external libraries are needed after import.

## Install once in desktop Excel (Windows)

1. Download [D86Worksheet.bas](D86Worksheet.bas) using GitHub's Raw/Download control.
2. Create a blank workbook. Save it as **D86.xlsm** (Excel Macro-Enabled Workbook).
3. Press **Alt+F11**, then **File > Import File**. Select D86Worksheet.bas.
4. Return to Excel, press **Alt+F8**, select **D86Build**, and run it.
5. Save the workbook. Enable macros only for your trusted local copy in accordance with your laboratory's security policy.
6. Before using it, run **D86SelfTest** from Alt+F8. It creates a temporary worksheet, checks the LIMS reference values and synthetic completed recovery case, then deletes that temporary sheet. It does not modify your existing D86 worksheet.

The source has been reviewed but not compiled or executed in Microsoft Excel in the development environment. This is an importable macro and worksheet builder, not a precompiled .xlsm download.

## Operation

- Blue cells are inputs. Automatic mode: enter pressure, calculated thermometer ID and raw temperature readings. The D86 3C constants are preloaded.
- Manual mode: enter corrected temperatures in the Manual C column. The Calculated C column remains formula-driven.
- A blank or zero temperature is unmeasured; IBP is optional. The reported whole-degree column is separate from the full-precision calculation.
- Enter measured recovery (mL), not the last recorded 5 mL point. If FBP is present and the run did not crack, enter measured residue (including an actual zero). Observed loss is derived automatically; corrected recovery/loss use the Registry equations.
- If cracked, leave residue empty. The formulas suppress residue and loss even if stale residue remains in its input cell. Cracking takes precedence over FBP, as in HTML.
- The three cut fractions recalculate as inputs change. Unknown cuts are blank, with a diagnostic status, not reported as true zero.
- Reference run populates de-identified numerical values. Clear run removes data but preserves calibration settings. Refresh graph recalculates and redraws the corrected curve; Export PNG refreshes it first and uses a compact 360:220 aspect ratio. Actual PNG resolution depends on Excel/display DPI.

## Verification and remaining differences

Reference (cracked): pressure 92.2 kPa, calculated thermometer 76.251; IBP 45 -> 47.6854940409 C; 75% 287 -> 280.6877224868 C; cracked 320 -> 310.6574113529 C; Naphtha 62.3635932%, Kerosene 11.7010028%, LGO blank; measured/corrected recovery 80.0%; residue and loss blank.

Synthetic completed: recovery 96 mL, residue 1 mL, pressure 93.3 kPa, FBP entered. Observed loss 3 mL, corrected loss 1.75%, corrected recovery 97.25%.

Both interfaces retain full precision, but native Excel and browser rendering are not pixel-identical. Excel graph refresh is explicit and the workbook uses a separate manual-input column to avoid overwriting formulas. The public macro is not a signed or validated production method. The Excel self-test and browser PNG download still need to be run on the intended workstation. Historical manual cut results are rounded to whole mL; the automated prototype displays one decimal percentage and three decimal fraction. Confirm final rounding rules, Base Type, density inputs, thermometer ID offset, and IIF mapping before operational use. No IIF export is fabricated without a known-good file.
