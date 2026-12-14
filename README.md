# Formula Trace for Excel on Mac

Select a cell in Excel and press **Control+Q** to see what feeds it or **Control+Shift+Q** to see which formulas use it. Follow references across worksheets with the arrow keys. **Escape** closes the explorer and returns to the original selection, even after a drill-down.

| In the explorer | Result |
| --- | --- |
| Up / Down or click a row | Preview a visible row in the worksheet. Up from the first child returns to its parent, then continues through the earlier rows. |
| Right | Open a worksheet group, a range or the direct links of a cell. Right again selects the first child. Other branches stay open. |
| Left | Collapse an open branch. From a closed row or a leaf, return to its parent. |
| **Expand all** / **Collapse all** | Open or fold the current list. You can also double-click the top row or repeat **Control+Q** for precedents or **Control+Shift+Q** for dependents there. |
| Double-click a group or range | Open or fold just that group. |
| Double-click an individual reference | Start a separate list for that cell. At its top, Up or Left returns to the earlier list. |
| H or **Highlight refs** | Select the current branch’s direct references on the selected row’s sheet. Press again to return to that row. |
| Home | Return to the top of the current list. |
| Escape or **Close (Esc)** | Clear the preview, return to the opening selection and close the pane or floating explorer. |
| Enter | Close and keep the previewed destination. |
| Control+Shift+M | Toggle the separate, workbook-saved Formula Map on the active sheet. |

See the [feature status and desktop test cases](TESTING.md) for supported workflows and open checks.

**Try the arrows.** On **Summary!B2**, press **Control+Q**, then **Down → Right**. The pane keeps Summary and Debt visible and opens Cash Flow!B4 to show B2 (200) and B3 (50). Press **Down** twice and then **Up** three times to return to Summary!B2. You can also click a row’s triangle to open or close it. Links load one branch at a time. A return arrow marks a circular link back to an ancestor.

## Exploring long lists

In the default view, a branch with **more than ten direct links** groups them by worksheet. A sheet with one link keeps its individual row. Select a worksheet heading to preview the first link. Press **Right** to see the members. A range such as **H2:H104** contains every cell in that rectangle. For scattered references the row shows **Links** and a count, so gaps stay out of the preview.

Use **Home** to return to the first row and repeat the current shortcut to open or fold the list. For example, 24 scattered dependents on two sheets can appear as two groups of 12. **Control+Shift+Q** on the top row opens both. Press it again to fold them. **Expand all** includes branches you have already explored. To trace a new level, select a cell and press **Right**.

Ranges of up to 1,000 cells open into individual cells. Larger ranges open in blocks. Use **Right** on a block to see more. A single **Expand all** generates at most 5,000 rows from ranges. Any remaining blocks can still be opened individually. The pane displays 100 rows per page and the arrow keys cross page boundaries. To trace a whole range as a new list, select its row and press the shortcut for the direction you want.

## Run on a Mac

1. Use Microsoft 365 desktop Excel for Mac with add-ins enabled and Node.js 22 or newer. The same portable files run on Intel and Apple silicon with the corresponding Node installation.
2. Save your work and quit Excel before the first launch so Excel picks up the new manifest. Clone this repository or extract its ZIP. Open **Start Formula Trace.command**. From Terminal you can run `bash "Start Formula Trace.command"` in the project folder. The compiled pane and its launcher are included.
3. Approve the Keychain prompt for the **Formula Trace localhost** certificate. The launcher serves the add-in on HTTPS port 3000 and attempts to install its manifest in Excel’s per-user sideload catalog. Excel loads Office.js from Microsoft’s CDN.
4. In the sample **Debt-Model-Mac.xlsx**, select **Home → Add-ins → Formula Trace** under Developer Add-ins. If the tile appears dimmed, press Tab until Formula Trace is outlined, then press Return. If it is missing after a new sideload, quit and reopen Excel while the launcher is running.
5. Select **Summary!B2** and press **Control+Q**. If Excel offers competing shortcuts, choose **Precedents (Formula Trace)**. Press Down twice to visit **Cash Flow!B4** and **Debt!B4**. Press Escape, then **Control+Shift+Q** and choose **Dependents (Formula Trace)** to find the two B7 formulas. On a Mac, **Command+Q** quits Excel.

Allow Excel to finish opening the workbook before using the shortcut. On a newly opened workbook, if the pane does not appear on the first press, try the shortcut again or choose **Home → Explore Formula**. After updating a running build, choose **Add-in options → Reload** in the Formula Trace pane to load the new code.

### If macOS protects Excel’s folder

The launcher keeps serving the pane if Excel’s catalog rejects the write. Use [Microsoft’s manual Finder procedure](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac) to copy this repository’s `manifest.xml` into `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef`. Keep one copy of this add-in’s manifest. Leave unrelated add-ins in place.

For later launches with the manifest already in place, double-click **Serve Formula Trace.command** or run `bash "Start Formula Trace.command" --serve-only` in this project folder. It starts HTTPS and uses the same Keychain prompt without accessing Excel’s container or opening Excel. Open the sample workbook yourself.

Keep the launcher open during use. Control+C stops the server, closes the local tint helper and removes this session’s certificate from the login keychain. The next launch checks for the previous certificate after an abrupt exit. To unregister Formula Trace, close Excel and remove just its manifest from the catalog. The launcher’s filename is `030c881e-c1db-4256-b653-21a708cec84d.manifest.xml`. The Finder copy is usually named `manifest.xml`.

### Temporary cell colors

On supported Mac desktops the original formula at the current level is blue and the active reference is amber. If both are visible on the same sheet, you see both colors. The local Mac helper draws transparent, click-through rectangles over the Excel grid. The pane sends only rectangle coordinates, color choices and a random session ID to the launcher on localhost. Cell text, formulas, sheet names and file paths stay out of that request. The helper requires Apple’s Swift tools (Xcode or its Command Line Tools) and ExcelApiDesktop 1.1. It needs no screen recording or Accessibility permissions.

The tint follows the current reference while Excel is in front. If you see **Color paused**, bring Excel forward and select a row in the explorer. Colors clear when you close the explorer. If the pane stops sending updates, the overlay expires in about a second. Excel’s own range selection remains available on other platforms, in split or right-to-left views and when the helper is unavailable.

**Already shaded cells keep their formatting.** The tint temporarily blends with the existing fill on screen. Tracing leaves fills, fonts, borders and conditional-format rules intact, even when you save during a preview. Excel can save the active selection as view state. **Esc** in the explorer clears the preview, closes the pane and returns to the opening selection. When leaving a preview range on another sheet, Formula Trace reduces it to the first cell if you have kept that selection. **Map** is a separate command that adds conditional formatting until toggled off.

**H** groups references on the active row’s worksheet, or on the first referenced worksheet when there are no links on the source sheet. Move to a row on another sheet and press H to see that sheet’s group. ExcelApi 1.18 supports disjoint selections. On older builds, or if an address list is too long for Excel, the first area is selected. The native tint shows up to 24 visible areas at once. [Excel’s RangeAreas reference](https://learn.microsoft.com/en-us/javascript/api/excel/excel.rangeareas) · [Desktop-only APIs](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/excel/excel-api-desktop-1-1-requirement-set)

**Ribbon shortcuts on Mac** are separate from Formula Trace. Under **Excel → Preferences → Accessibility → KeyTips**, select **Option**. Tap and release Option, then follow the displayed letters. [Microsoft’s KeyTips instructions](https://support.microsoft.com/en-gb/accessibility/windows/use-the-keyboard-to-work-with-the-ribbon)

## Run on Windows

1. Use your existing Node.js 22 or newer and a current Microsoft 365 desktop Excel with developer add-ins enabled. Excel uses the Office.js runtime from Microsoft's CDN.
2. Extract the whole portable ZIP to a new folder. Double-click **Start Formula Trace.cmd**. It starts the included compiled add-in using Node and serves the pane on https://localhost:3000. The portable launcher skips npm entirely.
3. Windows may ask you to trust the **Formula Trace localhost** certificate for your current account. The launcher registers the included manifest with Excel and opens **Debt-Model.xlsx** at **Summary!B2**. Select **Home → Explore Formula** if the pane is closed.
4. Keep the launcher open while tracing. Press **Ctrl+C** in the launcher to stop the server and remove the session certificate. If the window closes abruptly, the next run removes the previous session certificate. The private key exists only in the server process.
5. To remove this development add-in from your Excel account, stop the launcher and run this command in Command Prompt.

```bat
reg delete "HKCU\Software\Microsoft\Office\16.0\Wef\Developer" /v 030c881e-c1db-4256-b653-21a708cec84d /f
```

If port 3000 is busy, close the earlier launcher window before retrying. To check that the pane is served, open https://localhost:3000/help.html while the launcher is running.

## Desktop acceptance run

Close the earlier launcher and its sample workbook before starting this build. Use a workbook with Formula Trace loaded. If Excel asks which action owns a shortcut, choose the Formula Trace command to try it. The Home ribbon also includes **Explore Formula** and **Toggle Formula Map**. Worksheet shortcut assignments can be edited in the pane under **Keyboard shortcuts** on supported Excel versions.

| Action | Expected result |
| --- | --- |
| On the **Map example** sheet press **Ctrl+Shift+M**. | The revenue formulas in C4 and D4 take the copied-across color. E4 takes the hardcoded-number color. |
| Press **Ctrl+Shift+M** again. | The original pink fill and bold font on E4 are visible. On a disposable copy, save and reopen with the map on and repeat the removal check. |
| Select **Summary!B2**, press **Ctrl+Q**, then arrow down through the tree. | DSCR is 1.50x. The references to Cash Flow!B4 and Debt!B4 show 150 and 100. Previewing a reference selects it on the worksheet while the summary formula stays in the pane. |
| With Debt!B4 selected, press **Right**, **Down**, then **Up**. | Right reveals B2 (25) and B3 (75) beneath the debt-service formula. Down previews interest expense and Up returns to Debt!B4. Left collapses its children. |
| On **Debt!B5**, press **Control+Q**, **Down**, then **Right**. | The SUM range B2:B3 opens to show B2 (25) and B3 (75). Press Right to enter the range and Up to return to its heading. |
| Select **Cash Flow!B2** and press **Control+Shift+Q**, **Down**, then **Right** three times. | Cash Flow!B4 expands, the next Right moves to Summary!B2, and the last Right expands both B7 dependents. Down twice and Up four times returns to Cash Flow!B2. |
| Select **Summary!B2** in the grid and press **Ctrl+Shift+Q**, then **Down** twice. | The two dependent formulas are on Cash Flow!B7 and Debt!B7. Each step activates the corresponding sheet and selects B7. Excel supplies the dependent order. |
| Select **Map example!B6**, press **Ctrl+Q** and enable **Formula tree**. | IF has condition, true and false branches. Left and Right collapse and expand branches. Home selects the current root. Esc returns to the initial selection and closes. Enter closes at the previewed reference. |
| On **Summary!B2**, press **Ctrl+Q**, Down, Down, Right, Down and Esc. | The pane closes and Excel returns to **Summary!B2**. A second trace starts at the original cell. |

Each preview activates its worksheet and selects the cell or block. Desktop builds can scroll an offscreen reference into view. Hidden or protected cells that Excel cannot select are identified in the status line. Keep focus in the explorer for Escape and the arrow keys. When focus is in the grid, Excel owns those keystrokes.

The map uses a snapshot of the active sheet. Toggle off and on to refresh after edits. The rules are saved with the workbook when you save a mapped sheet. Colors and enabled categories are editable in **Map colors** and take effect on the next application. Formula categories compare relative R1C1 formulas to the formula immediately above and to the left. Unique formulas can be marked as cross-sheet, external, or literal-only. The map preserves the cell’s base fill and removes its own conditional-format rules on the second toggle.

The explorer uses one task pane. It traces a cell, a contiguous block or a disjoint worksheet selection in the active workbook and pages through all direct reference areas returned by Excel, 100 explorer rows at a time. The first 100 area values are prefetched. Later values load as you browse. The default view lists cell and range references. The optional formula tree parses common operators, parentheses, and function calls. Excel supplies values for the root and traced cells. Full intermediate-expression evaluation, in-tree editing, tracing into other workbooks, mapping grouped sheets, and version comparison are outside this build. Ctrl+Backspace is handled inside the explorer; the default return shortcut from the grid is Ctrl+Alt+B.

## Verification and source

For development, run `npm ci`. Run `npm run build:portable` to rebuild the compiled pane and bundled localhost certificate helper. Run `npm test` to compile TypeScript and execute the Office adapter and navigation tests against a simulated Excel host. Run `npx playwright install webkit` and `npm run test:browser` for the compiled pane’s keyboard test with a simulated Office host. Run `npm run validate` to submit the development manifest to Microsoft's validator.

The included workbook has synthetic formulas and cached results. To regenerate it, install Python's XlsxWriter and run `python scripts/make_fixture.py` after `npm ci`. Development sideload metadata in the workbook points to this manifest.

The bundled certificate helper uses node-forge under its bundled license. The Windows sample uses workbook sideload metadata from Microsoft’s Office Add-in Scripts templates. Its license is in the third-party directory.

Desktop tests in Excel for Mac 16.115.3 confirmed that Control+Q and Control+Shift+Q open the two trace directions and that arrow keys can follow references between sheets. See [TESTING.md](TESTING.md) for the tested cases, limitations and reproduction steps. The Windows launcher has also been opened in desktop Excel.
