# Formula Trace for Excel on Mac

Select a cell and press **Control+Q** to see which cells feed it. Press **Control+Shift+Q** to see which formulas use it. Follow references across worksheets and press **Escape** to close the trace and return to the original cell.

**[Download Formula Trace 1.0.4 for Mac](https://github.com/noahsilv/exceltracer/releases/download/v1.0.4/Formula-Trace-1.0.4.pkg)** · Apple silicon and Intel · macOS 14 or later

Apple notarized this Developer ID–signed installer. It installs only in your home Applications folder (`~/Applications`) and requires no administrator account. [Release notes](https://github.com/noahsilv/exceltracer/releases/tag/v1.0.4) · [Checksum](https://github.com/noahsilv/exceltracer/releases/download/v1.0.4/Formula-Trace-1.0.4.pkg.sha256)

**1.0.5 source preview** · The [floating window](#floating-window) opens by default on Mac, with resizable columns, a selectable formula below the list and a plain background. [Select several cells](#trace-several-cells-at-once) to trace their direct links without counting an overlap twice. The signed download above remains 1.0.4 while the new package is being verified.

**New in 1.0.4** — The taller floating window shows six complete rows for the long example below, up from two. [Compare both layouts](#floating-window). Switching to the right pane also brings a covered reference back into view.

**Formula Map** — Press **Control+Shift+M** to [check copied formulas](#formula-map). Filter the map to show just the formulas that differ from their neighbors.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/references-dark.png">
  <img src="docs/images/references-light.png" width="464" alt="The sample trace shows Summary B2 at 1.50x, Cash Flow B4 at 150 and Debt B4 at 100. Cash Flow B4 is selected.">
</picture>

[Install](#install-on-a-mac) · [Settings](#where-to-find-settings) · [Shortcuts](#keyboard-and-mouse-controls) · [Formula Map](#formula-map) · [Troubleshooting](#troubleshooting) · [Windows](#run-on-windows) · [Tests](TESTING.md)

## Install on a Mac

You need Microsoft 365 desktop Excel with developer add-ins enabled. The app includes a private runtime and a sample workbook. There is no Terminal setup, Homebrew, Node installation or Xcode requirement for the Mac installer.

1. Open the [signed package](https://github.com/noahsilv/exceltracer/releases/download/v1.0.4/Formula-Trace-1.0.4.pkg) in Finder and follow Installer. The only destination is your own account. Installation runs no scripts and leaves your login, certificate trust and Excel settings unchanged.
2. In Finder choose **Go → Home → Applications** and open **Formula Trace**. Leave **Open at login** enabled for automatic startup. Click **Set up for Excel**.
3. If permitted, approve **Formula Trace for Excel localhost**. This lets Excel load the add-in securely from this Mac. macOS can also ask about Login Items or folder access. A managed Mac may restrict these permissions. Follow your organization’s policy.
4. Click **Check connection** in the app toolbar. Once it passes, choose **Open sample in Excel**. If necessary, save your work, restart Excel and select **Home → Add-ins → Formula Trace**. If the add-in is missing, follow the [Finder steps](#if-macos-protects-the-excel-folder).
5. When Excel asks which command owns a shortcut, choose the Formula Trace action. **Home → Explore Formula** opens your saved trace view.
6. For local colors with AutoSave on, open the Mac app and choose **Enable local colors**. If permitted, approve only Formula Trace under **Privacy & Security → Accessibility**. You can still trace with Excel’s selection if you skip this step.

**Excel’s first-use prompt** — Excel may ask you to [review the add-in’s privacy information](https://support.microsoft.com/en-us/excel/get-an-office-add-in-for-excel) and choose **Continue**. Review the permissions before proceeding. The bundled Mac sample contains no embedded add-in or request to open a pane. Excel can save a hidden reference to the add-in after use.

**Sharing with someone else** — Send them the [installer link](https://github.com/noahsilv/exceltracer/releases/download/v1.0.4/Formula-Trace-1.0.4.pkg). Each person installs and completes setup under their own Mac account. The installer contains no workbook data from your Mac, personal settings or localhost private keys.

### Try the sample

The app opens a fresh copy of a synthetic workbook. Select **Summary!B2** and press **Control+Q**. The value is 1.50x, calculated from **Cash Flow!B4** (150) and **Debt!B4** (100). Press **Down**, then **Right** to expand Cash Flow!B4 and see B2 (200) and B3 (50).

Press **Escape** to return to Summary!B2. Press **Control+Shift+Q** to find **Cash Flow!B7** and **Debt!B7**, the two formulas that use the result. On a Mac, use the **Control** key (⌃). **Command+Q** quits the foreground app.

Try **Control+Shift+M** on the **Map example** sheet. In row 4, C4 and D4 match the formula to their left. E4 is a hardcoded input. Press the same shortcut again to restore the original colors.

## Where to find settings

| To change | Open |
| --- | --- |
| Right pane or floating window | Open **Home → Explore Formula**. In the floating window, click the sidebar icon and choose **Right pane**. In the pane, click **Floating window** below the direction buttons. |
| When the menu bar icon appears | In Finder, **Go → Home → Applications → Formula Trace → Settings → Menu bar icon**. |
| Startup at login | The **Open at login** checkbox in the Mac app. Check **System Settings → General → Login Items** if macOS requests approval. |
| Trace shortcuts | **Keyboard shortcuts** at the bottom of the right pane. On supported versions of Excel, clear a custom binding and save to restore its default. |
| Automatic shading | **Trace colors → Color cells automatically** in the right pane. **Clear colors** in either view pauses color for one trace. |
| Local AutoSave colors | Open **Formula Trace** in your home Applications folder and choose **Enable local colors**. Approve Accessibility if permitted. AutoSave stays on. |
| Formula Map categories and colors | **Map colors** in the right pane. The next application of the map uses your choices. |

<details>
<summary>See the Excel sidebar and Mac Settings window</summary>

**Excel sidebar** — The view switch sits directly below Precedents and Dependents. Expand **Trace colors** to change automatic shading or **Map colors** to filter the consistency map.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/right-pane-dark.png">
  <img src="docs/images/right-pane-light.png" width="310" alt="The Excel right pane shows the selected precedent, Clear colors, Trace colors, Map colors and Keyboard shortcuts.">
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

Choose **Right pane** or **Floating window** under **Open traces in**. Both views share the current trace, selected row and expanded branches. Both shortcuts remember the last view where Excel allows local storage. The published 1.0.4 installer starts in the right pane.

**1.0.5 preview** · The Mac helper opens a floating window on first use. An explicit right-pane choice still wins. Other Excel hosts keep their existing default.

- **Element** shows nested calculations in formula order. Click the chevron, or use **Right**, **Left** and **Space**. Collapsing a group keeps its summary visible. Selecting an operand marks its occurrence in the formula below the list. Drag across that formula to select and copy it.
- **Info** gives the role of a row. **Value** shows Excel’s displayed value. Simple groups can show exact integer subtotals. Other intermediate results stay blank when the add-in can’t calculate them reliably.
- **Location** shows the worksheet and address. A range name gets a location when Excel confirms both the target and its relationship to the current formula. A name defined on the current sheet takes precedence over a workbook name. Repeated uses have separate rows in the formula tree, even when they point to the same cell. Hover over a shortened label for its full text.
- Drag the right edge of a column header to resize. Double-click a header to fit the visible values. **Option**-double-click resets the widths. To resize from the keyboard, tab to a divider, press **Left** or **Right**, use **Return** to fit or **Home** to reset. Excel remembers the relative widths locally when storage is available.

Switching to **Right pane** reduces the visible grid. On desktop Excel with scrolling support, Formula Trace checks that the same cell or range is still selected. It brings the first block or spill into view when it fits, or keeps the first cell visible for a larger area. A worksheet selection you made manually stays in place.

The Mac window opens at the upper right of Excel to leave the left side of the sheet visible. The default window measures about 464 × 302 points including the toolbar, 20% narrower and 30% taller than the original. Drag the title bar to move it, or resize the window. Use the toolbar’s direction picker to switch between **Precedents** and **Dependents**. On Macs where the controls would spill into the overflow menu, the window can hide its title to keep the controls visible. The ellipsis menu offers **Back**, **Highlight refs**, **Formula tree** and **Close and return**.

Faint vertical dividers separate the four columns. Only the active row has a rounded outline in your Mac accent color. The list uses 12 px system text. In the Mac WebKit comparison it fits eight rows for a short formula, six for the example below, and four when both the source and selected formula are very long. Counts include the source and any group headers. The two formula areas scroll separately. Expanding or collapsing groups keeps the source formula in place. Deeply nested references use less indentation when the address needs the space.

Both images show the same formula at the same scale. The dimensions below refer to the area beneath the native toolbar.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/floating-comparison-dark.png">
  <img src="docs/images/floating-comparison-light.png" width="640" alt="The original window shows two rows. The taller window fits six, including F8:H11, J8:M11, P28:Q29 and M33.">
</picture>

**Mac appearance** — The Mac Settings window and floating explorer use [native AppKit Liquid Glass](https://developer.apple.com/documentation/appkit/nsglasseffectview) in their title bars on macOS 26 and later. The **Menu bar icon** picker uses the native glass style. **Check connection** moved into the Settings toolbar. Formulas and tables stay opaque for readability. Older Macs and systems with Reduce Transparency or Increase Contrast use a standard appearance. Excel hosts the right pane as web content. Light and dark appearances follow the system without changing the worksheet.

Click a worksheet cell and the floating trace leaves keyboard focus in Excel. **Grid selection · Esc returns** confirms the change. Press **Escape** to close the trace and return to the opening selection. If Excel keeps Escape, finish any edit, then click **Return** in the trace footer or press **Control+Option+B**. Click the title bar to resume trace navigation. Switching apps hides the window. Switching workbooks ends the previous trace session.

When the native panel is unavailable, supported clients use the [Office dialog](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/dialog-api-in-office-add-ins). Excel centers it and may impose a minimum height. If dialogs are blocked, tracing continues in the right pane.

### Right pane and long formulas

Open **Home → Explore Formula**. If the floating window appears, click its sidebar icon and choose **Right pane**. Hover over clipped addresses and values to read them in full. The source formula, the selected reference’s formula and the reference list each scroll independently. Long formulas expand to several lines before scrolling. Moving through the trace reveals the selected term when Excel’s links can be matched. **Formula tree** shows operators, repeated terms and individual arguments.

## Trace several cells at once

These counts and grouping rules apply to the 1.0.5 preview. Select a rectangle or Command-click separate areas on the same sheet. Press **Control+Q** for direct precedents or **Control+Shift+Q** for direct dependents. The Source row shows the size of your selection. The footer counts distinct linked cells across worksheets. A selected cell with no links still belongs to the selection that **Esc** restores.

Adjacent results share a row when they form a rectangle. For example, `B2:B5` and `B4:B7` on one worksheet appear as `B2:B7` with six cells. Press **Right** to browse them. The same address on another worksheet counts separately. Gaps stay out of the results. **H** selects links on one worksheet at a time.

If Excel supplies an unrecognized address or the results would split into too many pieces, the explorer keeps Excel’s original areas and omits the distinct count. On Excel versions before ExcelApi 1.18, only the first area can be reselected. A single formula keeps its original order and repeated terms.

## Exploring long lists

Disclosure arrows appear only for rows with children in the current view. Excel checks visible cells in the background as you scroll. A formula such as `=1/8` has no precedents, but **Formula tree** can show its operator and numbers. Press **Right** to try opening a cell while the check is pending or if Excel was busy. Each new trace checks its own links.

In the default view, a branch with **more than ten direct links** groups them by worksheet. A sheet with one link keeps its individual row. Select a worksheet heading to preview the first link. Press **Right** to see the members. A range such as **H2:H104** contains every cell in that rectangle. For scattered references the row shows **Links** and a count, so gaps stay out of the preview.

Use **Home** to return to the first row and repeat the current shortcut to open or fold the list. For example, 24 scattered dependents on two sheets can appear as two groups of 12. **Control+Shift+Q** on the top row opens both. Press it again to fold them. **Expand all** includes branches you have already explored. To trace a new level, select a cell and press **Right**.

Ranges of up to 1,000 cells open into individual cells. Larger ranges open in blocks. Use **Right** on a block to see more. A single **Expand all** generates at most 5,000 rows from ranges. Any remaining blocks can still be opened individually. The list shows up to 100 rows per page. The arrow keys cross page boundaries. In the narrow Mac window, use the left and right buttons in the footer to change pages. The full status appears on hover. To trace a whole range as a new list, select its row and press the shortcut for the direction you want.

**Back** keeps up to 100 destinations. Returning checks the current source in Excel. After an edit, or when an older large view has been discarded, the explorer rebuilds the list. It reselects the previous direct link if it still exists.

## Temporary cell colors

Excel selects the cell or range itself, even with frozen panes, scrolling or zoom. Tracing a dynamic array’s formula or one of its results selects the whole spill. Press **Enter** to go to the individual reference, or **Esc** to return to the opening cell. For a legacy array, Formula Trace uses the range Excel supplies.

**Control+Q** and **Control+Shift+Q** start with colors on by default. When the preview is available, the starting cell turns pink even on a blank worksheet. A blank cell has no precedents, but a formula can still use it. Move through the list to see the active precedent in blue or dependent in green. The source and active reference can appear together on the same sheet. Excel’s temporary formatting rules use dark text so you can read cells that normally have white text on a dark fill.

Choose **Clear colors** in either view to see the original fills and text colors immediately, including any colors that carry meaning in the model. **Color cells** resumes the preview. Clearing the current trace leaves the default unchanged. To turn off automatic shading for future traces, uncheck **Trace colors → Color cells automatically** in the right pane. Excel remembers the choice in local add-in storage when available. Moving to the next reference clears the previous colors. A worksheet click or closing the trace also removes them.

**With AutoSave on**, Formula Trace uses local colors automatically on supported Macs. Open the Formula Trace app once, choose **Enable local colors** and, if permitted, approve Formula Trace in **System Settings → Privacy & Security → Accessibility**. Start a trace in Excel. A pink outline and tint mark the source. Blue marks the current precedent and green marks the current dependent. A spill highlights the visible part of its returned range.

The Mac app checks the Excel window, Name Box and visible headers. When headers are slow to appear on an ordinary sheet, it can also check row heights and column widths against the visible grid. It checks the layout again when you change views. With AutoSave on, hidden rows, columns and sheets stay hidden. Colors leave the workbook’s formatting alone and stay invisible to collaborators. Excel may save the current selection and an add-in reference. Excel for the web can display an add-in warning if the local Mac add-in is unavailable there.

When a workbook first opens, Excel can expose its sheet tabs before its grid. Formula Trace asks Excel for the visible grid again and checks the selection before drawing. The Mac app ignores clicks on the tint. If you switch apps, it hides the tint. On returning, the pane can restore the same local preview if the selection is unchanged. The preview times out after 90 seconds without navigation. Moving to another reference resumes automatic colors unless you chose **Clear colors**.

If you see only the selection outline, turn on **View → Headings** and check that the Name Box shows a cell address. On a frozen or split sheet, Formula Trace waits for Excel to report the actual headers. If necessary, return to the sheet, select the formula in the grid and start the trace again. Open **Trace colors → Check grid** in the right pane to refresh the layout and retry a waiting preview. If the preview has timed out, move to another reference or choose **Color cells**.

To keep preview colors local in ordinary files too, turn on **Trace colors → Prefer local colors on this Mac even with AutoSave off** in the pane. Excel remembers this preference in local add-in storage when available. This choice affects color only. Hidden details can still open temporarily when AutoSave is off.

**With AutoSave off**, the default display uses [Excel conditional formatting](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-conditional-formatting) with a unique identifier per preview. It leaves the existing fills, fonts, borders and conditional rules in place. **Close the trace before saving.** Adding and removing rules can mark a workbook as changed. A save, crash or forced quit during a preview may leave a rule in the file. The add-in removes its rules after 90 seconds without navigation. If interrupted, a saved rule stops shading on recalculation after the expiry time. Check **Home → Conditional Formatting → Manage Rules** for formulas containing `FormulaTracePreview_` if a preview was interrupted.

Without local color support, AutoSaved files use Excel’s selection. The default formatting path also uses selection alone for read-only or protected files, protected sheets and blocks above 50,000 cells. Both paths limit previews to 24 areas. Excel can record the current selection as part of its workbook view.

**H** selects direct references on the current row’s worksheet. If the source sheet has no references, the first referenced worksheet opens. Move to another sheet’s row and press H to preview that group. Press H again to clear it. References to multiple cells in one spill count as one highlighted area. [ExcelApi 1.18](https://learn.microsoft.com/en-us/javascript/api/excel/excel.rangeareas) supports disjoint selections. On older builds or when an address list is too long, the first area is selected.

### Hidden details

Following a link can reveal a normally hidden worksheet and the referenced rows or columns inside a collapsed outline. Formula Trace records just the hidden rows and columns it opens. Moving to another reference, clicking in the worksheet, pressing Escape or closing the explorer restores that visibility. When Excel or the floating window reports that it has left the foreground, the explorer also restores temporary visibility. On a hidden sheet, restoring visibility takes priority over keeping a destination with Enter. No outline levels are removed, and unrelated groups stay as they were.

**Close the trace before saving.** Excel stores visibility in the workbook. Even a successful reveal and restore can mark the file as changed. A save during a reveal, a crash or a forced shutdown can preserve the temporary state. If Excel is busy, finish editing and retry Escape before saving.

The preview leaves AutoSave, read-only and protected workbooks, protected worksheets and very hidden sheets alone. It skips row reveals when a worksheet or table filter is active. To keep navigation responsive, automatic reveals cover up to 24 areas and check up to 512 rows and columns with potentially mixed visibility. Expand a large range and preview a smaller block to see its details.

## Formula Map

To check for a broken copy pattern, press **Control+Shift+M** or choose **Home → Toggle Formula Map**. On first use, Excel may offer **Macro** and **FormulaMap (Formula Trace)** for the same shortcut. Choose **FormulaMap** to assign the shortcut to the map. You can also use **Map** in the right pane.

**A map saves with the workbook, including with AutoSave.** The command adds identifiable conditional formatting to the active worksheet. Use it on a copy if you want the results to stay private. Press the same shortcut again, even after saving and reopening, to remove the map and reveal the underlying fills, fonts and rules. To refresh after changing formulas, turn the map off and on again. Mapping one worksheet leaves other worksheets alone.

Excel’s relative R1C1 notation lets formulas copied across or down compare equally even when their cell addresses change. Each formula is compared with the formula immediately to its left and the one above. The map compares the formulas themselves, even when different formulas return the same value.

| Default color | What the formula matches |
| --- | --- |
| Blue | Left only, copied across |
| Green | Above only, copied down |
| Taupe | Both neighbors |
| Gold | Neither neighbor, a unique formula |

For example, suppose D4 contains `=$B4*D$2` and you fill D4:F6 from it. F6 matches both neighbors. Replacing the multiplication in E5 with addition makes E5 gold. F5 still matches above and E6 still matches left. **Unique** is a cue to inspect a formula. It can also be the first cell of a valid block or the start of a different calculation.

<img src="docs/images/formula-map.svg" width="594" alt="D4 starts the copied block. E5 uses plus instead of multiplication and is gold. F5 matches above, E6 matches left and F6 matches both.">

Open **Home → Explore Formula**. If the floating window opens, use its sidebar icon to choose **Right pane**. Scroll below the reference list and expand **Map colors**. Scroll inside the list of swatches to reach **Empty cell** and **Restore defaults**.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/map-controls-dark.png">
  <img src="docs/images/map-controls-light.png" width="342" alt="Map colors with both unique formula options and the four default swatches for copied and unique formulas.">
</picture>

- **Show only unique formulas** hides copied formulas, inputs and labels. Use it to scan a dense model for exceptions.
- **Analyze unique formulas** separates cross-sheet links, external links and recognizable constant-only expressions into their own colors. Turn it off for one color on all unmatched formulas.
- The legend also distinguishes validated inputs, numbers and logical values, and text labels. **Empty cell** is off by default. Uncheck a category to leave it unchanged, choose a color swatch to customize it or use **Restore defaults**. Changes apply to the next map.

The map uses the sheet’s value area. On sheets spanning more than two million cells, it checks up to two million populated cells in up to 512 areas and skips the blank space between them. Turn off **Empty cell** for these sheets. Larger or more fragmented sheets get a size warning. [How the map is tested](TESTING.md#formula-map-in-desktop-excel)

## Updates and removal

**Upgrade** — Quit Formula Trace from the Mac app, install the [new package](https://github.com/noahsilv/exceltracer/releases/download/v1.0.4/Formula-Trace-1.0.4.pkg) and reopen it from **Go → Home → Applications**. Keep the existing certificate and manifest. Use **Check connection**, then **Add-in options → Reload** in Excel if the pane was already open. Expand **Keyboard shortcuts** and look for **Formula Trace 1.0.4**. If Excel still shows an older version, save your work before restarting Excel.

To check the installed version, use the number in **Keyboard shortcuts**. Excel may separately display `1.2.0.0`, the version of the add-in manifest used across app updates.

**Keychain approval** — Moving from a locally built preview to the signed app can require approval for the new signing identity. If prompted, choose **Authorize saved key** in Formula Trace. Only approve **Formula Trace for Excel localhost key**. **Always Allow** lets this app reuse that item. **Allow** works once. The app checks its own key silently during normal startup. macOS controls future approvals. **Renew certificate** is for an expired or missing certificate or key.

**Remove** — Choose **Remove setup** in Formula Trace before moving the app to the Trash. This stops the helper, unregisters its login item, revokes the managed certificate, deletes its key and removes an unchanged manifest created by the app. If a step fails, follow the message and retry. A manually copied manifest may need [separate removal](#if-macos-protects-the-excel-folder). Leave other add-ins in place.

## Troubleshooting

| Symptom | What to check |
| --- | --- |
| Formula Trace is missing | Open the app in your home Applications folder and choose **Check connection**. In Excel try **Home → Add-ins**. If the tile is dimmed, use Tab to outline it and press Return. See the Finder steps below. |
| The formula text highlights but the cell doesn’t | Check **Trace colors → Color cells automatically**. With AutoSave on, enable local colors in the Mac app. Keep Excel or the floating explorer in front, then try **Trace colors → Check grid** in the right pane. [See display limits](#temporary-cell-colors). |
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

Excel draws the selection. Local colors send the Mac helper numeric cell bounds, palette indices, a temporary identifier and, when needed, the dimensions of the visible grid. The floating view receives the current page of trace rows, values and formula text locally. It keeps them in a temporary web view without logging or storing workbook content. Local colors use macOS Accessibility only to read Excel window geometry, headers and the Name Box. This permission is optional and can be revoked at any time. The app does not record the screen. For an active trace, it registers a temporary Escape shortcut and releases it when the trace closes, the foreground app changes or the selection check expires. [Architecture and permissions](MAC-DIRECT.md)

The add-in requires ExcelApi 1.13 and SharedRuntime 1.1. Automatic scrolling uses ExcelApiDesktop 1.1 where available. Tracing works on cells, contiguous blocks and disjoint areas in the active workbook. It follows direct links supplied by Excel. Cross-workbook tracing, editing inside the tree, full intermediate-expression evaluation, grouped-sheet mapping and version comparison are outside this release.

## Run the portable version on a Mac

For development, use the [source ZIP](https://github.com/noahsilv/exceltracer/archive/refs/tags/v1.0.4.zip) or clone this repository. Quit the packaged launcher first. The portable version requires Node.js 22 or later for development.

1. Save your work and quit Excel before the first launch. Double-click **Start Formula Trace.command**, or run `bash "Start Formula Trace.command"` in the project folder.
2. Approve the session’s localhost certificate if permitted. The launcher starts HTTPS, attempts to add the manifest to Excel’s catalog and opens the synthetic sample. Follow the [Finder steps](#if-macos-protects-the-excel-folder) with the repository’s `manifest.xml` if needed.
3. In **Debt-Model-Mac.xlsx**, open **Home → Add-ins → Formula Trace** and try the sample shortcuts. Keep the launcher running.
4. For later sessions with the manifest installed, double-click **Serve Formula Trace.command** or run `bash "Start Formula Trace.command" --serve-only`. This serves the add-in without opening Excel or accessing its container.
5. Press **Control+C** in the launcher to stop the server and remove the session certificate. The next launch checks for an earlier certificate after an abrupt exit. To unregister the portable add-in, quit Excel after saving your work and remove only its verified manifest from the catalog.

## Run on Windows

1. Use your existing Node.js 22 or newer and a current Microsoft 365 desktop Excel with developer add-ins enabled. Excel uses the Office.js runtime from Microsoft's CDN.
2. Extract the [source ZIP](https://github.com/noahsilv/exceltracer/archive/refs/tags/v1.0.4.zip) to a new folder. Double-click **Start Formula Trace.cmd**. It starts the included compiled add-in using Node and serves the pane on https://localhost:3000. The portable launcher skips npm entirely.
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

Use Node.js 22 or later and run `npm ci`. Run `npm run build:portable` to rebuild the compiled pane and localhost certificate helper. Run `npm test` for TypeScript and unit tests. Use `npm run test:stress` for bounded high-volume checks of formulas, maps, previews, navigation history and memory. See [the 1.0.4 checks](TESTING.md#104-taller-floating-window) and [the full review](TESTING.md#100-review-and-stress-tests). Install WebKit with `npx playwright install webkit`, then run `npm run test:browser` for keyboard and layout checks. The optional `npm run validate` submits the development manifest to Microsoft’s validator.

### Build the Mac installer

The [release download](https://github.com/noahsilv/exceltracer/releases/download/v1.0.4/Formula-Trace-1.0.4.pkg) is signed and notarized. For a local development package, use Apple’s Command Line Tools and the macOS SDK. Run `npm run package:mac` and `npm run test:pkg -- --browser --stress` after the setup above. The build verifies the official Node.js installer’s checksum and signature, the synthetic workbook and the list of included assets.

The local preview and development ZIP in `dist/` are unsigned. For distribution follow the [Developer ID signing and notarization steps](MAC-DIRECT.md#sign-and-notarize-the-installer). Validate a signed release with `npm run test:pkg -- --release --browser --stress`.

To verify your download, put the [SHA-256 file](https://github.com/noahsilv/exceltracer/releases/download/v1.0.4/Formula-Trace-1.0.4.pkg.sha256) beside the package and run `shasum -a 256 -c Formula-Trace-1.0.4.pkg.sha256` in that folder.

```text
7eebddc42728e7c9a304ae19da48debe68c9fb9faffa2f7ebc846e15871e0784  Formula-Trace-1.0.4.pkg
```

The included workbook has synthetic formulas and cached results. To regenerate it, install Python's XlsxWriter and run `python scripts/make_fixture.py` after `npm ci`. Development sideload metadata in the workbook points to this manifest.

The bundled certificate helper uses node-forge under its bundled license. The Windows sample uses workbook sideload metadata from Microsoft’s Office Add-in Scripts templates. Its license is in the third-party directory.
