# Formula Trace verification

The synthetic workbook was tested in Microsoft Excel for Mac 16.115.3. After choosing Formula Trace in the shortcut conflict prompts, Control+Q on Summary!B2 showed Cash Flow!B4 (150) and Debt!B4 (100). Control+Shift+Q showed the two B7 dependents (0.50x and Pass). Repeated arrow presses moved between sheets without a mouse. These observations cover this host and sample.

## Evidence and release checks

### 0.2.1 review

After updating the localhost files, a previously opened workbook still had the earlier pane in memory. **Add-in options → Reload** loaded 0.2.1 without restarting Excel. The version was visible under **Keyboard shortcuts**. The desktop retest confirmed that Escape worked after a worksheet click. A separate Mac ribbon utility was also found to intercept Escape while idle. Check for shortcut conflicts if the pane never receives the key.

The review covered the first-party parser, trace outline, selection and navigation code, keyboard and close handlers, overlay, Formula Map, both launchers, localhost server, certificate lifecycle, manifest, fixture generation, build scripts, installer and automated tests. The dependency check used npm advisory data. Third-party libraries did not receive a line-by-line security audit.

| Finding | Fix and verification |
| --- | --- |
| Excel kept Escape after clicking the previewed cell | Reproduced on Cash Flow!B4 in Excel for Mac. Restoring keyboard focus to the row and asking Excel for the visible task pane when needed let Escape close at Summary!B2 after clicks on both Cash Flow!B4 and Debt!B7. |
| Escape failed after clicking another worksheet cell | In desktop Excel, automated keystrokes closed the pane at Summary!B2 immediately after opening it and after clicking Cash Flow!B2 while previewing Cash Flow!B4. WebKit also checks that Enter keeps the new selection and that the worksheet return shortcut works when the host retains focus. |
| A shortcut could arrive before the pane module loaded | Associated both trace actions early. The first Control+Q and Control+Shift+Q worked in separate fresh desktop sessions. The WebKit suite holds the module request and sends each command before releasing it. |
| A close request could be ignored after a rejected hide or a focus transition | WebKit covers a rejected hide, unavailable source, key release alone, rapid navigation, an active shortcut field and a delayed blur after native close. |
| Repeated range expressions, negative references and merged areas could lose or duplicate links | Regression tests cover range coverage, overlapping areas, named inputs, whole columns, repeated groups and re-expanding an explored cell. |
| A single map shortcut could execute twice | WebKit delivers the key via both the pane and the Office action in either order and requires one operation. Clearing a custom key restores the default and leaves unrelated conflicts untouched. |
| The Mac launcher could duplicate an existing Finder sideload | Tests cover current, old, duplicate and unrelated files, blocked folders, declined trust, port conflicts and shutdown during startup. |

The Mac package check verifies the sharing ZIP contents, checksum, current-user installation domain, no install scripts, bundle signatures and both CPU architectures. It compares the extracted assets to the source, serves them using bundled Node and real TLS, exercises the compiled overlay with an empty frame, and stops the server. It uses a disposable home and simulated Keychain commands. The extracted launcher was also opened and visually inspected on Apple silicon. These checks do not install the app into the user profile or establish Apple notarization. The Windows launcher was reviewed but was not rerun in this Mac pass.

For release verification run `npm test`, `npm run test:browser`, `npm audit`, `npm run validate`, `npm run package:mac` and `npm run test:pkg`. The manifest validator checks the development manifest. A real desktop workbook is still required to check how Excel delivers keyboard events.

In the Mac desktop run, Escape from Debt!B2 after drilling into Debt!B4 returned to Summary!B2 and closed the pane. The native X from Debt!B7 also restored Summary!B2. The helper reported a visible panel with Excel in front. The pane uses **Color paused** when it is waiting for the native highlight to appear.

With the expanded-row build, both B4 branches stayed open in Excel for Mac. Cash Flow showed 200 and 50, and Debt showed 25 and 75 before visiting their children. Six Up presses moved from Debt!B3 through Debt!B2, Debt!B4, Cash Flow!B3, Cash Flow!B2 and Cash Flow!B4 to Summary!B2. The selected sheet and address matched each row. For dependents, the path from Cash Flow!B2 through Cash Flow!B4 and Summary!B2 showed both B7 formulas together. Right on the final leaf kept the list open. Up returned through all five rows. Left collapsed a branch, Right reopened it, and Escape closed the pane at Cash Flow!B2.

On a disposable copy, the group preview selected Map example!E4 and B4 together. Saving mid-preview preserved E4’s pink fill, bold font, medium blue bottom border, value of 80 and single conditional-format rule. The saved worksheet XML contained no new formatting rules or drawings. Excel retained the active selection as view state. Escape returned to G6 alone and closed the pane.

### Grouped traces in Excel for Mac 16.115.3

In a disposable copy of the sample, Summary!D2 had 24 scattered precedents on Cash Flow and Debt. Summary!D5 had 24 scattered dependents on the same two sheets. Each list opened as two groups of 12. Repeating Control+Q on the first source or Control+Shift+Q on the second expanded both groups. A further press folded them. Right opened one group in place, Up returned from the first member to its heading, and Left folded it. The **Expand all** button and double-clicking the top row also toggled the list.

Summary!D6 had the contiguous dependent range Debt!H2:H104. Right exposed 103 cells. Next page selected H100, Up selected H99, and Down returned to H100. Escape closed at D6. The 1,001 precedents in Debt!D2:D1002 opened in smaller ranges, with D2:D12 first and D992:D1002 last. Opening the first block and moving down and back up selected D2, D3 and D2.

The shaded copy had ten preformatted cells across three sheets. The Mac helper reported **Cell color on** during the preview. The copy was saved with twelve disjoint Cash Flow cells highlighted, then saved again after Escape. Both saves retained all ten pink or green fills, bold fonts, the medium blue bottom borders on pink cells, all ten values and two conditional font-color rules. No drawing was added. The first save recorded the disjoint selection. The second showed a single cell on each tested sheet. These checks used worksheet and style XML, alongside Excel’s reported selection.

### Automated checks

- The outline tests exercise the ten-link boundary, sparse and rectangular groups, nested branches, formula view, whole rows and columns and bounded expansion of large ranges.
- The adapter tests exercise single-cell, block and disjoint selections, drilling and returning, errors, paging, and scroll requests. The map tests exercise classification, rule cleanup and preservation of other rules in a simulated workbook.
- The WebKit test runs the compiled pane over HTTPS with a simulated Excel host. It exercises keyboard navigation, page changes, highlighting, both trace directions, the shortcut editor, Escape, Enter, native close events and manual selection changes. It sends a single shortcut through both the pane and the Office command in either order to check for double toggles.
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
| Grouped precedents | On a disposable copy, put numbers in D2:D25 on Cash Flow and Debt. In Summary!D2 sum the even-numbered cells D2, D4, …, D24 on both sheets as separate arguments. Check for two groups of 12. Expand one, confirm D3 is absent, return to the root and toggle both groups with Control+Q. |
| Grouped dependents | Set Summary!D5 to 5. In even-numbered rows F2 through F24 on both sheets, enter formulas referring to Summary!$D$5. Trace D5 with Control+Shift+Q. Press the shortcut again to expand the two groups, then again to fold them. |
| Range paging | Set Summary!D6 to 6 and fill Debt!H2:H104 with formulas using Summary!$D$6. Trace dependents of D6. Open the range, move to the second page and press Up to cross back. Also try a SUM of Debt!D2:D1002 in Summary!D4. Check the first and last subranges and drill down to individual cells. |
| Multiple source areas | On Debt select B2, B3 and an unrelated blank cell. Trace dependents. Both B4 and B5 use the inputs. Inspect grouping, include any shared dependent once, and verify Home restores the source areas. |
| Close and return | From Summary!B2 follow Debt!B4 and preview an input. Escape should close at Summary!B2, including from a pane input. Enter on a reference should close at that reference. Control+Option+B in the grid returns to the source. |
| Temporary color | On a disposable Mac sample only, add a blue bottom border and a conditional font color rule to the existing pink, bold Map example!E4. Enter `=E4+B4+Debt!B4` in G6. Trace it, press H and check that E4 and B4 are highlighted. Save the copy while previewing, then press Escape. Reopen and inspect E4’s original formatting, rule and value. Check that no formatting rule or shape was created by tracing. |
| Manual move | With a reference group highlighted, change sheets manually. Check that the tint clears and closing with Excel’s X respects your new selection. |
| Map and restore | On Map example compare C4 and D4 (copied formulas) with E4 (hardcoded). Record the categories and colors. Save with the map on, quit, reopen and remove it. E4 should retain its original pink fill and bold type. Repeat on grouped sheets and with pre-existing conditional formats. |
