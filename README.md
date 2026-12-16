# Formula Trace for Excel on Mac

Select a cell and press **Control+Q** to see which cells feed it. Press **Control+Shift+Q** to see which formulas use it. Follow references across worksheets and press **Escape** to close the trace and return to the original cell.

**[Download Formula Trace 0.3.7 for Mac](https://github.com/noahsilv/exceltracer/releases/download/v0.3.7/Formula-Trace-0.3.7.pkg)** · Apple silicon and Intel · macOS 14 or later

Apple notarized this Developer ID–signed installer. It installs only in your home Applications folder (`~/Applications`) and requires no administrator account. [Release notes](https://github.com/noahsilv/exceltracer/releases/tag/v0.3.7) · [Checksum](https://github.com/noahsilv/exceltracer/releases/download/v0.3.7/Formula-Trace-0.3.7.pkg.sha256)

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/references-dark.png">
  <img src="docs/images/references-light.png" width="580" alt="The sample trace shows Summary B2 at 1.50x, Cash Flow B4 at 150 and Debt B4 at 100. Cash Flow B4 is selected.">
</picture>

[Install](#install-on-a-mac) · [Settings](#where-to-find-settings) · [Shortcuts](#keyboard-and-mouse-controls) · [Troubleshooting](#troubleshooting) · [Windows](#run-on-windows) · [Tests](TESTING.md)

## Install on a Mac

You need Microsoft 365 desktop Excel with developer add-ins enabled. The app includes a private runtime and a sample workbook. There is no Terminal setup, Homebrew, Node installation or Xcode requirement for the Mac installer.

1. Open the [signed package](https://github.com/noahsilv/exceltracer/releases/download/v0.3.7/Formula-Trace-0.3.7.pkg) in Finder and follow Installer. The only destination is your own account. Installation runs no scripts and leaves your login, certificate trust and Excel settings unchanged.
2. In Finder choose **Go → Home → Applications** and open **Formula Trace**. Leave **Open at login** enabled for automatic startup. Click **Set up for Excel**.
3. If permitted, approve **Formula Trace for Excel localhost**. This lets Excel load the add-in securely from this Mac. macOS can also ask about Login Items or folder access. A managed Mac may restrict these permissions. Follow your organization’s policy.
4. Click **Check connection** in the app toolbar. Once it passes, choose **Open sample in Excel**. If necessary, save your work, restart Excel and select **Home → Add-ins → Formula Trace**. If the add-in is missing, follow the [Finder steps](#if-macos-protects-the-excel-folder).
5. When Excel asks which command owns a shortcut, choose the Formula Trace action. The **Home → Explore Formula** ribbon button also opens the right pane.

**Sharing with someone else** — Send them the [installer link](https://github.com/noahsilv/exceltracer/releases/download/v0.3.7/Formula-Trace-0.3.7.pkg). Each person installs and completes setup under their own Mac account. The installer contains no workbook data from your Mac, personal settings or localhost private keys.

### Try the sample

The app opens a fresh copy of a synthetic workbook. Select **Summary!B2** and press **Control+Q**. The value is 1.50x, calculated from **Cash Flow!B4** (150) and **Debt!B4** (100). Press **Down**, then **Right** to expand Cash Flow!B4 and see B2 (200) and B3 (50).

Press **Escape** to return to Summary!B2. Press **Control+Shift+Q** to find **Cash Flow!B7** and **Debt!B7**, the two formulas that use the result. On a Mac, use the **Control** key (⌃). **Command+Q** quits the foreground app.

## Where to find settings

| To change | Open |
| --- | --- |
| Right pane or floating window | In Excel, **Home → Explore Formula → Open traces in**. In the floating window, click the sidebar icon. |
| When the menu bar icon appears | In Finder, **Go → Home → Applications → Formula Trace → Settings → Menu bar icon**. |
| Startup at login | The **Open at login** checkbox in the Mac app. Check **System Settings → General → Login Items** if macOS requests approval. |
| Trace shortcuts | **Keyboard shortcuts** at the bottom of the right pane. On supported versions of Excel, clear a custom binding and save to restore its default. |
| Formula Map categories and colors | **Map colors** in the right pane. The next application of the map uses your choices. |

<details>
<summary>See the Excel sidebar and Mac Settings window</summary>

**Excel sidebar** — The view switch sits directly below Precedents and Dependents.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/right-pane-dark.png">
  <img src="docs/images/right-pane-light.png" width="310" alt="The Excel right pane with the Open traces in switch, a reference list and the Keyboard shortcuts section.">
</picture>

**Mac app** — Check connection is in the top-right corner. Menu bar icon is below Open at login. These examples use test data.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/settings-dark.png">
  <img src="docs/images/settings-light.png" width="480" alt="The Formula Trace app with Check connection in the toolbar, login controls and the menu bar icon picker in Settings.">
</picture>

</details>

### Menu bar icon

**While Excel is open** is the default. **When Excel is in front** hides the icon when another app has focus, including the floating Formula Trace window. You can also choose **Always** or **Never**. The setting is remembered on this Mac.

Closing Settings or hiding the icon keeps the helper running. Reopen Formula Trace from Finder to change a setting, use **Check connection** or choose **Quit Formula Trace**. Quitting stops the current session. Open the app again to resume.

## Keyboard and mouse controls

| Action | Result |
| --- | --- |
| **Control+Q** / **Control+Shift+Q** | Trace precedents / dependents. Repeating the active shortcut at the top row opens or folds the list. |
| **Up**, **Down** or click a row | Preview the row in the worksheet. Up from the first child returns to the parent. |
| **Right** | Expand a worksheet group, range or cell with children. Right again selects the first child. |
| **Left** | Collapse the branch, or move to its parent if already closed. |
| **Home** | Return to the top of the current list. |
| **Expand all** / **Collapse all** | Open or fold the current groups and branches you’ve explored. Double-clicking the top row also toggles them. |
| Double-click a group or range | Toggle that group or range. |
| Double-click an individual reference | Start a separate list for that cell. Use **Back**, **Control+Backspace**, or Up or Left at its top to return. |
| **H** / **Highlight refs** | Select the current branch’s direct references on one sheet. Press again to return to the row. |
| **Escape** | Clear the preview, close the trace and restore the opening selection. The floating footer’s **Return** button and the pane’s **Close (Esc)** do the same. |
| **Enter** (Return key) / **Keep** | Close at the selected destination when the explorer has focus. |
| **Control+Option+B** on Mac / **Ctrl+Alt+B** on Windows | Close and return from the worksheet, or return to the original cell after keeping a destination. |
| **Control+Shift+M** | Toggle the separate Formula Map on the active sheet. Its rules are saved with the workbook. |

## Floating window

Choose **Right pane** (the default) or **Floating window** under **Open traces in**. Both views share the current trace, selected row and expanded branches. Both shortcuts remember the last view where Excel allows local storage.

The Mac window opens at the upper right of Excel to leave the left side of the sheet visible. Its default content area is 580 × 180 points. Drag the title bar to move it, or resize the window. Use **Precedents** or **Dependents** in the toolbar. The ellipsis menu offers **Back**, **Highlight refs**, **Formula tree** and **Close and return**.

**New in 0.3.7** — The Mac Settings window and floating explorer use [native AppKit Liquid Glass](https://developer.apple.com/documentation/appkit/nsglasseffectview) in their title bars on macOS 26 and later. The **Menu bar icon** picker uses the native glass style. **Check connection** moved into the Settings toolbar. Formulas and tables stay opaque for readability. Older Macs and systems with Reduce Transparency or Increase Contrast use a standard appearance. Excel hosts the right pane as web content. Light and dark appearances follow the system without changing the worksheet.

Click a worksheet cell and the floating trace leaves keyboard focus in Excel. **Grid selection · Esc returns** confirms the change. Press **Escape** to close the trace and return to the opening selection. Click the title bar to resume trace navigation. Switching apps hides the window. Switching workbooks ends the previous trace session.

When the native panel is unavailable, supported clients use the [Office dialog](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/dialog-api-in-office-add-ins). Excel centers it and may impose a minimum height. If dialogs are blocked, tracing continues in the right pane.

### Right pane and long formulas

Open **Home → Explore Formula** to see the sidebar. Hover over clipped addresses and values to read them in full. The source formula, the selected reference’s formula and the reference list each scroll independently. Long formulas expand to several lines before scrolling. Moving through the trace reveals the selected term when Excel’s links can be matched. **Formula tree** shows operators, repeated terms and individual arguments.

## Exploring long lists

Disclosure arrows appear only for rows with children in the current view. Excel checks visible cells in the background as you scroll. A formula such as `=1/8` has no precedents, but **Formula tree** can show its operator and numbers. Press **Right** to try opening a cell while the check is pending or if Excel was busy. Each new trace checks its own links.

In the default view, a branch with **more than ten direct links** groups them by worksheet. A sheet with one link keeps its individual row. Select a worksheet heading to preview the first link. Press **Right** to see the members. A range such as **H2:H104** contains every cell in that rectangle. For scattered references the row shows **Links** and a count, so gaps stay out of the preview.

Use **Home** to return to the first row and repeat the current shortcut to open or fold the list. For example, 24 scattered dependents on two sheets can appear as two groups of 12. **Control+Shift+Q** on the top row opens both. Press it again to fold them. **Expand all** includes branches you have already explored. To trace a new level, select a cell and press **Right**.

Ranges of up to 1,000 cells open into individual cells. Larger ranges open in blocks. Use **Right** on a block to see more. A single **Expand all** generates at most 5,000 rows from ranges. Any remaining blocks can still be opened individually. The pane displays 100 rows per page and the arrow keys cross page boundaries. To trace a whole range as a new list, select its row and press the shortcut for the direction you want.

## Temporary cell colors

On supported Macs a blue tint marks the source formula and amber marks the active reference. Both can appear when the cells are visible on the same sheet. The app draws click-through overlays above Excel. Tracing preserves existing fills, fonts, borders and conditional formatting, including when you save during a preview. Excel may save the active selection as view state.

The preview clears when you close the explorer or click a worksheet cell. If updates stop, the tint expires in about a second. If **Color paused** appears, bring Excel forward and select a trace row. Excel’s own selection remains available in split or right-to-left views, on other platforms or where the native overlay is unavailable.

**H** groups references on the active row’s worksheet, or on the first referenced worksheet when there are no links on the source sheet. Move to a row on another sheet and press H to see that sheet’s group. ExcelApi 1.18 supports disjoint selections. On older builds, or if an address list is too long for Excel, the first area is selected. The native tint shows up to 24 visible areas at once. [Excel’s RangeAreas reference](https://learn.microsoft.com/en-us/javascript/api/excel/excel.rangeareas) · [Desktop-only APIs](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/excel/excel-api-desktop-1-1-requirement-set)

### Formula Map

**Map**, **Home → Toggle Formula Map** or **Control+Shift+M** adds conditional formatting to the active sheet. Saving the workbook saves those rules. Toggle again to remove Formula Trace’s rules and reveal the underlying formatting. Toggle off and on to refresh after edits.

The map compares relative R1C1 formulas with the cells above and to the left. It can distinguish copied formulas, hardcoded numbers, cross-sheet references, external links and literal-only formulas. Edit categories and colors under **Map colors** before applying a new map.

## Updates and removal

**Upgrade** — Quit Formula Trace from the Mac app, install the [new package](https://github.com/noahsilv/exceltracer/releases/download/v0.3.7/Formula-Trace-0.3.7.pkg) and reopen it from **Go → Home → Applications**. Keep the existing certificate and manifest. Use **Check connection**, then **Add-in options → Reload** in Excel if the pane was already open. Expand **Keyboard shortcuts** and look for **Formula Trace 0.3.7**. If Excel still shows an older version, save your work before restarting Excel.

**Keychain approval** — Moving from a locally built preview to the signed app can require approval for the new signing identity. If prompted, choose **Authorize saved key** in Formula Trace. Only approve **Formula Trace for Excel localhost key**. **Always Allow** lets this app reuse that item. **Allow** works once. The app checks its own key silently during normal startup. macOS controls future approvals. **Renew certificate** is for an expired or missing certificate or key.

**Remove** — Choose **Remove setup** in Formula Trace before moving the app to the Trash. This stops the helper, unregisters its login item, revokes the managed certificate, deletes its key and removes an unchanged manifest created by the app. If a step fails, follow the message and retry. A manually copied manifest may need [separate removal](#if-macos-protects-the-excel-folder). Leave other add-ins in place.

## Troubleshooting

| Symptom | What to check |
| --- | --- |
| Formula Trace is missing | Open the app in your home Applications folder and choose **Check connection**. In Excel try **Home → Add-ins**. If the tile is dimmed, use Tab to outline it and press Return. See the Finder steps below. |
| Port 3000 is busy | Quit the earlier Formula Trace launcher before starting another copy. Leave unrelated services alone. |
| A shortcut opens a different tool | Choose the Formula Trace command when Excel asks. Review **Keyboard shortcuts** in the right pane and any ribbon utility’s bindings. |
| Escape stays in Excel | Finish any cell edit, then use **Control+Option+B** on Mac or **Ctrl+Alt+B** on Windows. Reload an older pane. In a floating trace, clicking the title bar gives the explorer keyboard focus. |
| The menu bar icon is missing | Reopen Formula Trace from Finder and check **Settings → Menu bar icon**. The helper still runs when its icon is hidden. |
| No glass is visible | Check the macOS version and accessibility settings. Glass is confined to native controls and title bars. |

### If macOS protects the Excel folder

1. Click **Copy manifest and open folder** in the app. If Formula Trace is missing, press **Command+V** in Finder.
2. If the folder did not open, choose **Copy folder path**, press **Shift+Command+G** in Finder, paste the path and press Return. The path is `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef`. If needed and permitted, create the `wef` subfolder inside Excel’s Documents folder. Use **Show manifest** to copy the file.
3. Keep one copy with add-in ID `030c881e-c1db-4256-b653-21a708cec84d`. Check this ID before replacing or removing a generic `manifest.xml`. Leave unrelated add-ins alone. Save your work before restarting Excel. [Microsoft’s sideload instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)

**Excel KeyTips** are separate from Formula Trace. In **Excel → Preferences → Accessibility → KeyTips**, choose **Option**, then tap and release Option to see the available ribbon letters. [Microsoft’s KeyTips instructions](https://support.microsoft.com/en-gb/accessibility/windows/use-the-keyboard-to-work-with-the-ribbon)

## What runs on this Mac

Excel uses Office.js and requires HTTPS for the task pane. The app serves the add-in at `https://localhost:3000` on the two loopback addresses. Its one-year certificate is restricted to localhost and stored in the current account’s login Keychain. Excel still loads Office.js from Microsoft. The package needs no external Formula Trace server.

For temporary colors, the pane passes coordinates, a session ID and color choices. The floating view also receives the current page of trace rows, values and formula text locally. It keeps them in a temporary web view without logging or storing workbook content. The app uses no screen recording or Accessibility permissions. For an active trace, it registers a temporary Escape shortcut and releases it when the trace closes, the foreground app changes or the selection check expires. [Architecture and permissions](MAC-DIRECT.md)

The add-in requires ExcelApi 1.13 and SharedRuntime 1.1. Native shading also uses ExcelApiDesktop 1.1. Tracing works on cells, contiguous blocks and disjoint areas in the active workbook. It follows direct links supplied by Excel. Cross-workbook tracing, editing inside the tree, full intermediate-expression evaluation, grouped-sheet mapping and version comparison are outside this release.

## Run the portable version on a Mac

For development, use the [source ZIP](https://github.com/noahsilv/exceltracer/archive/refs/tags/v0.3.7.zip) or clone this repository. Quit the packaged launcher first. The portable version requires Node.js 22 or later and uses Apple’s Swift tools for optional tinting.

1. Save your work and quit Excel before the first launch. Double-click **Start Formula Trace.command**, or run `bash "Start Formula Trace.command"` in the project folder.
2. Approve the session’s localhost certificate if permitted. The launcher starts HTTPS, attempts to add the manifest to Excel’s catalog and opens the synthetic sample. Follow the [Finder steps](#if-macos-protects-the-excel-folder) with the repository’s `manifest.xml` if needed.
3. In **Debt-Model-Mac.xlsx**, open **Home → Add-ins → Formula Trace** and try the sample shortcuts. Keep the launcher running.
4. For later sessions with the manifest installed, double-click **Serve Formula Trace.command** or run `bash "Start Formula Trace.command" --serve-only`. This serves the add-in without opening Excel or accessing its container.
5. Press **Control+C** in the launcher to stop the server and remove the session certificate. The next launch checks for an earlier certificate after an abrupt exit. To unregister the portable add-in, quit Excel after saving your work and remove only its verified manifest from the catalog.

## Run on Windows

1. Use your existing Node.js 22 or newer and a current Microsoft 365 desktop Excel with developer add-ins enabled. Excel uses the Office.js runtime from Microsoft's CDN.
2. Extract the [source ZIP](https://github.com/noahsilv/exceltracer/archive/refs/tags/v0.3.7.zip) to a new folder. Double-click **Start Formula Trace.cmd**. It starts the included compiled add-in using Node and serves the pane on https://localhost:3000. The portable launcher skips npm entirely.
3. Windows may ask you to trust the **Formula Trace localhost** certificate for your current account. The launcher registers the included manifest with Excel and opens **Debt-Model.xlsx** at **Summary!B2**. Select **Home → Explore Formula** if the pane is closed.
4. Keep the launcher open while tracing. Press **Ctrl+C** in the launcher to stop the server and remove the session certificate. If the window closes abruptly, the next run removes the previous session certificate. The private key exists only in the server process.
5. To remove this development add-in from your Excel account, stop the launcher and run this command in Command Prompt.

```bat
reg delete "HKCU\Software\Microsoft\Office\16.0\Wef\Developer" /v 030c881e-c1db-4256-b653-21a708cec84d /f
```

If port 3000 is busy, close the earlier launcher window before retrying. To check that the pane is served, open https://localhost:3000/help.html while the launcher is running.

## Desktop acceptance run

<details>
<summary>Reproduce the navigation and formatting checks on a disposable copy of the sample</summary>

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

Each preview activates its worksheet and selects the cell or block. Desktop builds can scroll an offscreen reference into view. The status line identifies any hidden or protected cells Excel cannot select.

To test worksheet focus in the floating window, start from **Summary!B2**, open a trace and press **Escape**. Repeat, click **A5**, press **Down**, then **Escape**. Down should move to A6. Both Escapes should close the trace and return to B2.

</details>

See [TESTING.md](TESTING.md#evidence-and-release-checks) for release-specific results, including which steps ran in Excel and which used a simulated Office host.

## Verification and source

Use Node.js 22 or later and run `npm ci`. Run `npm run build:portable` to rebuild the compiled pane and localhost certificate helper. Run `npm test` for TypeScript and unit tests. Install WebKit with `npx playwright install webkit`, then run `npm run test:browser` for keyboard and layout checks. The optional `npm run validate` submits the development manifest to Microsoft’s validator.

### Build the Mac installer

The [release download](https://github.com/noahsilv/exceltracer/releases/download/v0.3.7/Formula-Trace-0.3.7.pkg) is signed and notarized. For a local development package, use Apple’s Command Line Tools and the macOS SDK. Run `npm run package:mac` and `npm run test:pkg -- --browser` after the setup above. The build verifies the official Node.js installer’s checksum and signature, the synthetic workbook and the list of included assets.

The local preview and development ZIP in `dist/` are unsigned. For distribution follow the [Developer ID signing and notarization steps](MAC-DIRECT.md#sign-and-notarize-the-installer). Validate a signed release with `npm run test:pkg -- --release --browser`.

To verify your download, put the [SHA-256 file](https://github.com/noahsilv/exceltracer/releases/download/v0.3.7/Formula-Trace-0.3.7.pkg.sha256) beside the package and run `shasum -a 256 -c Formula-Trace-0.3.7.pkg.sha256` in that folder.

```text
d28d82dec828cca8c4d80a3909c84118289968f448d083bcba65214fec37da6e  Formula-Trace-0.3.7.pkg
```

The included workbook has synthetic formulas and cached results. To regenerate it, install Python's XlsxWriter and run `python scripts/make_fixture.py` after `npm ci`. Development sideload metadata in the workbook points to this manifest.

The bundled certificate helper uses node-forge under its bundled license. The Windows sample uses workbook sideload metadata from Microsoft’s Office Add-in Scripts templates. Its license is in the third-party directory.
