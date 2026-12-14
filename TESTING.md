# Formula Trace verification

The synthetic workbook was tested in Microsoft Excel for Mac 16.115.3. After choosing Formula Trace in the shortcut conflict prompts, Control+Q on Summary!B2 showed Cash Flow!B4 (150) and Debt!B4 (100). Control+Shift+Q showed the two B7 dependents (0.50x and Pass). Repeated arrow presses moved between sheets without a mouse. These observations cover this host and sample.

## Evidence and release checks

In the Mac desktop run, Escape from Debt!B2 after drilling into Debt!B4 returned to Summary!B2 and closed the pane. The native X from Debt!B7 also restored Summary!B2. The helper reported a visible panel with Excel in front. The pane uses **Color paused** when it is waiting for the native highlight to appear.

With the expanded-row build, both B4 branches stayed open in Excel for Mac. Cash Flow showed 200 and 50, and Debt showed 25 and 75 before visiting their children. Six Up presses moved from Debt!B3 through Debt!B2, Debt!B4, Cash Flow!B3, Cash Flow!B2 and Cash Flow!B4 to Summary!B2. The selected sheet and address matched each row. For dependents, the path from Cash Flow!B2 through Cash Flow!B4 and Summary!B2 showed both B7 formulas together. Right on the final leaf kept the list open. Up returned through all five rows. Left collapsed a branch, Right reopened it, and Escape closed the pane at Cash Flow!B2.

On a disposable copy, the group preview selected Map example!E4 and B4 together. Saving mid-preview preserved E4’s pink fill, bold font, medium blue bottom border, value of 80 and single conditional-format rule. The saved worksheet XML contained no new formatting rules or drawings. Excel retained the active selection as view state. Escape returned to G6 alone and closed the pane.

- The adapter tests exercise single-cell, block and disjoint selections, drilling and returning, errors, paging, and scroll requests. The map tests exercise classification, rule cleanup and preservation of other rules in a simulated workbook.
- The browser test runs the compiled pane over HTTPS with a simulated Excel host. It exercises successive arrows, drill and return, both trace directions, same-sheet highlights, focus in the shortcut editor, Escape, Enter, the native close event and manual selection changes.
- The overlay tests validate the clipping and coordinate calculations, same-origin request checks, workbook handoff and helper shutdown. The Mac test also asks Swift to type-check the AppKit source.
- The Mac launcher test checks the sideload manifest and real HTTPS response in a temporary home directory. On macOS it uses Apple’s certificate verifier. The test substitutes for interactive Keychain trust and the Excel launch. The workflow runs the browser test in WebKit on both Mac processor architectures. [Mac workflow](.github/workflows/test.yml)
- Excel supplies direct links within the active workbook. The test cases below describe how to check more hosts and workbook layouts. [Microsoft’s dependency API limits](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-ranges-precedents-dependents)

## Desktop keyboard and map checks

Use a fresh copy of the same sample workbook in Excel. Record the add-in and Excel builds and whether a shortcut conflict prompt appeared. For each keystroke capture the active workbook, sheet, selected address, focused window or pane, displayed formula, highlight colors and whether the next keystroke works without a mouse.

| Case | Observable result to check |
| --- | --- |
| Precedents of Summary!B2 | Control+Q exposes Cash Flow!B4 (150) and Debt!B4 (100). Arrow through both, follow Debt!B4 into its inputs, and return to the same sibling. Check the active sheet and selection after every arrow and record any ordering difference. |
| Dependents of Summary!B2 | Control+Shift+Q exposes Cash Flow!B7 and Debt!B7. Move forward and backward. Check that the source formula stays visible and the grid highlights the expected B7 on each sheet. |
| Nested dependents | Start on Cash Flow!B2. Press Control+Shift+Q, Down and Right three times. Both B7 references appear under Summary!B2. Press Down twice, Right at the leaf, then Up four times. Confirm the source and both open branches remain visible in the list. |
| Compact pane | Shorten the window. Expand the last visible row and verify it scrolls just enough to show the children that fit. Arrow back up past the sticky column header. The active row should remain in view. |
| Multiple source areas | On Debt select B2, B3 and an unrelated blank cell. Trace dependents. Both B4 and B5 use the inputs. Inspect grouping, include any shared dependent once, and verify Home restores the source areas. |
| Close and return | From Summary!B2 follow Debt!B4 and preview an input. Escape should close at Summary!B2, including from a pane input. Enter on a reference should close at that reference. Control+Option+B in the grid returns to the source. |
| Temporary color | On a disposable Mac sample only, add a blue bottom border and a conditional font color rule to the existing pink, bold Map example!E4. Enter `=E4+B4+Debt!B4` in G6. Trace it, press H and check that E4 and B4 are highlighted. Save the copy while previewing, then press Escape. Reopen and inspect E4’s original formatting, rule and value. Check that no formatting rule or shape was created by tracing. |
| Manual move | With a reference group highlighted, change sheets manually. Check that the tint clears and closing with Excel’s X respects your new selection. |
| Map and restore | On Map example compare C4 and D4 (copied formulas) with E4 (hardcoded). Record the categories and colors. Save with the map on, quit, reopen and remove it. E4 should retain its original pink fill and bold type. Repeat on grouped sheets and with pre-existing conditional formats. |
