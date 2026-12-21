# Formula Trace verification

The synthetic workbook was tested in Microsoft Excel for Mac 16.115.3. After choosing Formula Trace in the shortcut conflict prompts, Control+Q on Summary!B2 showed Cash Flow!B4 (150) and Debt!B4 (100). Control+Shift+Q showed the two B7 dependents (0.50x and Pass). Repeated arrow presses moved between sheets without a mouse. These observations cover this host and sample.

## Evidence and release checks

### 1.0.5 Mac release

Apple accepted the signed installer built from `43e2517`. The stapled ticket validated and Gatekeeper accepted the installer and extracted app as Notarized Developer ID. The installer permits only `CurrentUserHomeDirectory` and runs no installation scripts.

All 143 unit tests and 63 stress tests passed. The signed helper served 2,200 verified HTTPS reads over 20 isolated restarts. The open file descriptor count stayed at 15. Native checks covered both CPU architectures, window placement, toolbar controls and Escape handling. WebKit used a simulated Office host to exercise the extracted add-in, including the floating outline and multi-cell tracing.

The installed app matched the extracted payload and reused its saved localhost identity without a prompt. macOS verified the TLS connection. Both loopback addresses served the 1.0.5 pane with the saved certificate.

In Excel for Mac 16.118, two disposable copies of the bundled sample opened at Summary!B2. **Control+Q** followed by Down reached Cash Flow!B4 and Debt!B4. **Control+Shift+Q** reached Cash Flow!B7 and Debt!B7. Escape returned to B2 in both copies. Both closed without saving.

**Accessibility observation.** During the dependent trace the collapsed direction picker exposed “Precedents” as its macOS accessibility value. The trace identified both rows as dependents and Excel selected the expected cells. The visible picker label was not independently verified.

### 1.0.5 multi-cell tracing

The synthetic Office host starts at `Start!B2,C8,B3`. Its two formulas use overlapping ranges on Report and share `Other!B2`. The two directions each have seven unique links on two sheets. The browser regression checks the footer, cell counts, expansion, movement, worksheet highlight and return to the original disjoint selection. `tests/properties.test.mjs` also compares random rectangles with a set of individual addresses. Set `FT_PROPERTY_RUNS=50000` for an extended run.

For desktop acceptance, use a disposable workbook with sheets Start, Report, Other, Totals and Cross. Keep C8 blank. Put the numbers 20 through 70 in steps of 10 in Report B2:B7 and 450 in Other B2.

| Enter in | Formula |
| --- | --- |
| Start B2 | `=SUM(Report!B2:B5)+Other!B2` |
| Start B3 | `=SUM(Report!B4:B7)+Other!B2` |
| Totals D2 and D3 | `=Start!B2` |
| Totals D4 and D5, Cross D2 | `=Start!B2+Start!B3` |
| Totals D6 and D7 | `=Start!B3` |

Select B2, C8 and B3 on Start. **Control+Q** should list Report B2:B7 once and Other B2 once. **Control+Shift+Q** should list Totals D2:D7 once and Cross D2 once. Expand each six-cell result and check its individual values. Verify **H** on each sheet, then press **Esc** and check all three source cells. Also try the contiguous block B2:B3. Repeat in the right pane and floating window, in light and dark mode. Confirm that only the selected row takes the accent border and the table retains its previous height.

### Floating outline development preview

Run `npm test`, then `npm run test:browser`. The browser suite exercises the production loopback bridge and both ends of the trace with a simulated Office host. Set `FT_BROWSER_STRESS=1` for 128 window layouts per engine. Set `TRACE_VISUAL_DIR` to a private scratch directory to capture synthetic examples in both appearances.

For desktop Excel, run `python3 tests/make-outline-fixture.py`. Open only the new file printed by the script. Use **Control+Q** on the following cells and **Escape** after each check.

| Source in the disposable workbook | Expected result |
| --- | --- |
| Summary B2 | 80. Folding the 1,600 subtotal hides just B5 and C9. FX and Scale stay visible. |
| Summary B3 | 100. The location ends in F12. The footer contains the complete cross-sheet formula. |
| Summary B4 | 192. The 640 product is a child of the 1,920 sum. |
| Summary B5 | 6. Volumes selects Inputs D5 through D7, including the shaded middle cell. |
| Summary B6 | 5. The sheet-local name LocalRate points to Ops E9. |
| Summary B8 and Debt Model B8 | The same IF expression evaluates to 6 and 12. Both FX occurrences point to Inputs F4 on Summary and to Debt Model F4 on Debt Model. |
| Summary B2 with **Control+Shift+Q** | B7 is a dependent. |

After closing the trace, save and close the disposable copy. Run the same script with the file path as its only argument to check the eight formulas, five defined names, original fills and absence of preview rules. A browser run alone does not verify desktop Excel.

**Desktop check on 21 December 2026.** The local preview passed the cases above in Excel for Mac in dark mode with AutoSave off. The first **Right** key reached the sum without resizing Element. Folding the group moved focus back from its selected operand. Location resized by dragging and by double-clicking, retained its width across traces and returned to the default with **Option**-double-click. Each of the two FX rows jumped to the correct cell and marked its own occurrence in the formula. The saved sample passed the file check.

**Keyboard limit.** Escape sent to the floating window returned to the source, including after a worksheet click. With Excel targeted directly, Down moved B5 to B6 and automated Escape left B6 selected in both the preview and 1.0.4. **Control+Option+B** on 1.0.4 returned to B2. These app-directed events leave the physical post-click Escape shortcut unverified.

**Separate browser checks.** WebKit and Chrome each passed 128 layout cases with a simulated Office host. Both appearances, all four column dividers and 8,192-character formulas were covered. The before and after images show the web content below the native toolbar. Light mode in desktop Excel and live cloud synchronization were outside this check.

### 1.0.4 taller floating window

[Compare the two windows](README.md#floating-window) on the same synthetic formula. A uses the 1.0.1 renderer. B uses the corrected 1.0.4 renderer. Both came from signed packages. The comparison shows only the content below the toolbar. The AppKit test measured the entire window at 464 × 302 points, down from 580 in width and up from 232 in height. The reference list uses 12 px system text and the formula uses 11.5 px monospaced text.

| Complete rows visible in WebKit | A | B |
| --- | ---: | ---: |
| Short formula | 3 | 8 |
| Summary!R35 with twelve references | 2 | 6 |
| 8,192-character formula and long selected formula | 1 | 4 |

These counts include the source and group headings. The comparison used 100 simulated rows to measure available space. Chromium wrapped the R35 formula onto fewer lines and showed seven rows in B. The right pane and the centered Office dialog keep their own sizing.

- The stricter address check failed on the first candidate. In a narrow window a deeply nested `XFD1048576` could be shortened in **Reference** while still fitting in **Location**. The final layout uses available space for indentation after reserving room for the address and disclosure button. The test checks actual text overflow as well as the text bounds.
- A separate scan of the signed payload exercised 6,160 combinations of pagination, formula length and status messages and 432 address cases in WebKit and Chromium. It covered 22 widths and five heights per engine, including the minimum size, width breakpoints, long sheet names, tree mode on and off, large column labels, percentages and parenthesized amounts.
- The Mac offscreen test checks the direction selector and menus after laying out the title bar. The test exercises the real AppKit window and WebKit renderer. The keyboard and dock/undock cases in the browser suite use a simulated Office host.
- The local suite passed all 126 tests. The extended run included 500,000 generated cases, 26,752 viewport cases and a 20,000-level tree. The Node heap grew 0.15 MiB after collection.
- In the original 1.0.3 candidate the macOS 26.7.3 runner put both toolbar menus into overflow. The local Mac on macOS 27.2 kept them visible. The test now checks the direction, view and actions controls after layout. The corrected Mac app uses a compact picker and gives the controls priority over the title if needed. A local offscreen sweep passed 236 light and dark resize samples in both directions. An offscreen copy with deliberately oversized labels put every control into overflow. Allowing a hidden title for an empty toolbar brought all three controls back. The full title returned at 720 points. Swift 6 type checking passed for arm64 and x86_64. The existing Keychain compatibility functions still emit deprecation warnings.
- The 1.0.2 candidate triggered a memory check when 333 detached DOM rows were still reachable after the first collection. In a 7,200-session repeat covering 136,800 observed rows the same event cleared after an additional 152 ms. The total collected heap change was +0.30 MiB. The updated test allows up to 902 ms for additional collection passes in separate tasks, keeps all weak references until the check ends, fails immediately on an attached row and requires zero surviving rows before the next batch. A negative control that deliberately held one row failed as intended. These checks measure one isolated Chromium page. They cannot identify the cause of a previous Mac freeze.
- The supplied sample has no embedded add-in or auto-open instruction. The app has no **Continue** onboarding dialog. The launcher’s two confirmation alerts concern certificate replacement and setup removal. The first-use prompt described by the tester was not reproduced. Excel can present its own [add-in privacy prompt](https://support.microsoft.com/en-us/excel/get-an-office-add-in-for-excel).
- In Excel for Mac 16.118, **Control+Q** on Summary!R35 in the installed 1.0.3 candidate opened the native panel. **Expand all** showed six complete rows in the long example, including the source and the group. Left collapsed the first range, Up selected **Links**, and Right returned to F8:H11. That run revealed that **Previous** and **Next** crowded out the reminder to close before saving on a trace longer than one page.
- A regression test reproduced the clipped message on the signed 1.0.3 panel. It failed at 464 × 250 even with a short source formula. The previous test accepted the full message in a tooltip. The new test checks visible text, actual width, the accessibility label, both page buttons, the hidden-cell warning and short and long selected formulas. On 1.0.4, compact page arrows preserve space for **Close before saving**. Switching between **Expand all** and **Collapse all** keeps the formula area steady.
- Apple accepted the 1.0.4 package with no issues. Gatekeeper accepted the stapled installer and the extracted app. The app matched its signed contents before stapling and could reuse the existing localhost identity without prompting. The isolated helper served 2,200 HTTPS requests across 20 restarts and held 15 open descriptors throughout the checks. The heap after collection grew by 0.21 MiB. A two-second idle sample used 0.07% of one CPU core with resident memory steady at 102.9 MiB.
- The [Mac workflow](https://github.com/noahsilv/exceltracer/actions/runs/50513457321) passed on Apple silicon and Intel. The installed Mac app matched the signed payload, reused its existing certificate and served the same 22 assets through localhost. The helper listened only on the IPv4 and IPv6 loopback interfaces. The native-only stylesheet also matched.
- In the packaged WebKit test with a simulated Office host, temporary Excel colors and the local preview each expired after 90.1 seconds. Moving to another reference resumed the preview. The local preview created no formatting rule. The same run passed 128 floating layouts, 100 additional keyboard sessions, 24 round trips between the floating window and the pane, and an 8,192-character formula with 198 references.

### 1.0.2 compact floating window candidate

The initial comparison for the 1.0.2 candidate was rendered with the same synthetic formulas, 580 × 180 point content area, 13 px system text and 12 px formula text. The native toolbar and the right pane are unchanged. These are measured row counts, including the source row. They describe the supplied layouts at their default size.

| Formula area | Original | Compact |
| --- | ---: | ---: |
| Single line | 3 | 4 |
| Three lines | 2 | 3 |
| Long source and long selected formula | 1 | 2 |

The original renderer also scrolled one pixel past the correct edge when moving down the list. The updated renderer rounds the absolute scroll position. The 20 px disclosure target stays within its row. The comparison used WebKit and Chromium in light and dark modes. The signed package passed 120 additional layout checks per engine across 15 window sizes, four formula combinations and two appearances. Each check traversed a 100-row list in both directions, including jumps to the last row and back. Run the browser commands below with `FT_BROWSER_STRESS=1` to repeat the expanded set.

- All 126 automated tests passed. The extended workload passed again, including 500,000 generated cases, frozen and clipped views, formula comparisons and the 20,000-level tree. The post-collection Node heap delta was +0.16 MiB.
- The signed Mac renderer handled an 8,192-character formula, 198 references and separate scrolling. Each engine completed 24 switches between the right pane and floating window. On a simulated first shortcut the native window opened once, with no focus request to the hidden pane. Excel owns add-in privacy and shortcut prompts. These checks do not grant or suppress consent.
- Apple accepted the exact submitted installer. After stapling, Gatekeeper accepted the app and package as Notarized Developer ID. The distribution contained only a current-user installation domain and no install scripts. Across 20 isolated helper restarts, 2,200 HTTPS asset reads passed with 15 descriptors throughout. The measured post-collection heap delta was +0.24 MiB. The idle sample used 0.08% of one CPU core for two seconds, with resident memory stable at 104.6 MiB.

### 1.0.1 docked reference checks

Excel for Mac 16.118 reproduced a clipping problem in 1.0.0 on a disposable worksheet with the first two columns and first three rows frozen at 75% zoom. Moving the open trace from **Floating window** to **Right pane** could leave Summary!R35 selected beyond the new right edge. The local renderer correctly skipped the invisible cell. Pressing **Home** in the trace brought the source back.

The new check uses the smaller worksheet viewport before redrawing. It verifies the worksheet and selected area, leaves frozen axes alone and scrolls only as needed. It requests the whole leading block or spill if it fits. For a larger range it uses the first cell. The check must never reselect a cell, undo a later grid click or write worksheet formatting.

- The two focused tests reproduced the missing scroll and clipped spill on the previous code. The corrected version passed them in the Excel adapter and in the Mac panel simulation. The latter uses a selected reference on a different worksheet and checks the scroll before local colors are redrawn.
- All 126 automated checks passed. The extended run added 26,752 simulated viewport cases to the existing stress workload below. The Swift 6 build passed type checking. The default compiler also stopped warning about reading the Excel bundle identifier from a default argument. The file-based login Keychain compatibility calls still produce deprecation warnings.

- With `FT_BROWSER_STRESS=1`, the signed payload passed 24 changes to the right pane and back per engine in WebKit and Chromium. The simulated worksheet alternated wide and narrow viewports, checked that only covered cells triggered a scroll and verified the same selection without worksheet writes.
- Apple issued a notarization ticket. After stapling, Gatekeeper accepted the installer and the extracted app. The app contents matched the payload before stapling. In 20 isolated restarts the helper served all 2,200 requests, held 15 descriptors at each check and retained an additional 0.24 MiB of heap after collection. A separate two-second idle sample used 0.07% of one core and kept resident memory at 101.7 MiB.
- The [Mac workflow](https://github.com/noahsilv/exceltracer/actions/runs/50495664139) passed on Apple silicon and Intel. The signed 1.0.1 pane released all 68,400 tracked row elements over 3,600 Chromium sessions. After the first 600 sessions, the measured JavaScript heap stayed between 2.73 and 2.80 MiB. The change between the first and last 60-session batches was +0.26 MiB. These measurements cover the isolated browser page.
- In the simulated Office host, both temporary Excel rules and local colors expired after 90.1 seconds in WebKit. In Chromium the times were 90.2 and 90.1 seconds. In both engines the next arrow resumed automatic colors and the local preview created no workbook rule.

To repeat the desktop check, run `python3 -B tests/make-preview-fixture.py --overlap` and open the generated copy in Finder. Size the Excel window so R35 is visible near the right edge in the floating view and would be covered by the sidebar. Trace R35, choose **Right pane** from the window toolbar and verify that R35 remains visible without pressing **Home**. Repeat with **Prefer local colors on this Mac even with AutoSave off** enabled on a fresh copy. After Escape, save only the test copy and run `python3 -B tests/check-preview-fixture.py "PATH"`. Restore any preferences changed for the test.

#### Desktop check on 1.0.1

Excel for Mac 16.118 loaded 1.0.1 from the signed, installed helper. With the sample at 75% zoom and two columns and three rows frozen, pressing **Control+Q** on Summary!R35 opened the native window. Choosing **Right pane** kept R35 selected and scrolled it into the first visible unfrozen column without pressing **Home**. The status remained **Temporary colors · Close before saving**. Switching to local colors removed the temporary Excel rule. After closing, saving and inspecting the disposable file, all nine original conditional rules, the 512 test cells including 262 prefilled cells, the hidden sheet and collapsed groups were intact. No preview rules remained. Excel retained a hidden add-in reference with no auto-open property. This test used AutoSave off.

#### Additional desktop coverage on 1.0.0

On the frozen worksheet, **H** combined 10 same-sheet references into eight areas after overlapping spill references were merged. A second **H** returned to R35. The preview followed a partially shaded block, the anchor and a member of a six-cell spill, a 160-cell spill, a four-cell legacy array, a 320-cell range, a collapsed row and column group and a hidden worksheet. Moving away restored the temporary visibility changes. In local color mode with AutoSave off, Excel still reported the original pink fill and five unfilled cells during the six-cell preview.

Applying Formula Map to that worksheet colored 372 cells and skipped all 164 spill results. After clearing the map, ending the trace and saving, the workbook checker found no preview or map rules. The 512 additional cells, including 262 with pre-existing fills, retained their styling. All nine original conditional rules, including icons, data bars and a scale, remained in their original scopes and order. **Control+Option+B** closed the trace and returned from P29 to R35 after a manual click and a worksheet arrow.

These desktop color checks used a local file. A web-to-desktop edit arriving in an already open AutoSave workbook during a local preview remains unverified. The earlier saved-file check is separate.

### 1.0.0 review and stress tests

This review followed the trace from the manifest and ribbon through Office.js, address and expression parsing, expansion, the pane and dialog, the native Mac window, local HTTPS and packaging. It also covered the generated portable build, fixture generation, tests and documentation. Third-party dependencies were checked against npm advisories. They did not receive individual source audits.

The review used [Google’s reviewer checklist](https://google.github.io/eng-practices/review/reviewer/looking-for.html) for design, concurrency and scope, the [Swift and TypeScript review guides](https://github.com/awesome-skills/code-review-skill) for implementation details, [systematic debugging](https://github.com/obra/superpowers/tree/main/skills/systematic-debugging) to reproduce failures before changing code and [fast-check](https://github.com/dubzzz/fast-check/tree/main/skills/javascript-testing-expert) for seeded properties. External guides supplied criteria. Only the locked development dependency `fast-check` runs inside the tests.

| Area | Regression checked |
| --- | --- |
| Formula parsing | Repeated cell references, quoted sheet names, errors, spill and implicit-intersection operators, mixed absolute addresses and malformed ranges. |
| Navigation | A 6,000-level chain previously exhausted the call stack. Iterative traversal now handles folding, reopening and changing views. Back verifies a fresh source inspection and discards stale nested rows after an edit. |
| Memory | Closing drops retained rows, formulas and history. Up to 100 destinations are kept while the cached outlines collectively use at most 12,000 loaded rows. Older large views rebuild on Back. |
| Color and visibility | A row insertion can move a preview tag. Cleanup follows the exact tag, preserves unrelated rules and allows retry after a rejected close. Leaving the foreground restores temporary visibility. |
| Mac display | Fragmented headers cannot cause a local tint to paint across an unmeasured gap. The app skips unverified positions, limits native panels and drops stale queued movement on focus loss. |
| Formula Map | Changed operators in copied blocks, mixed references, validation, literal and cross-sheet formulas, no-fill options, spill outputs, priority over existing rules, cancellation and removal. Sparse sheets have explicit cell and area limits. |

#### Repeatable local runs

Use Node.js 22 or later. Run the following from a clean checkout on macOS. The two browser runs use real keyboard events with a simulated Excel host.

```sh
npm ci
npm run build:portable
npm test
FT_PROPERTY_RUNS=100000 npm run test:stress
npx playwright install webkit
FT_BROWSER_STRESS=1 npm run test:browser
CHROMIUM_EXECUTABLE="/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" FT_BROWSER_STRESS=1 npm run test:browser
git diff --exit-code -- public/build portable
```

`npm run test:stress` uses a 192 MiB Node heap limit and one test file at a time. The default is 50,000 trials per property. The longer run doubles this to 500,000 generated cases in all using seed 314159. The [Mac workflow](.github/workflows/test.yml) runs the ordinary tests, WebKit, packaging and the native checks on Apple silicon and Intel. Run the extended stress suite separately.

- The local suite passed 124 tests. The extended run included 24,000 simulated preview changes, 4,000 spill and visibility cycles, 100,000 queued key events, 20,000 levels of depth, 25,000 links in one list, whole-sheet subdivisions, 26,000 ordinary jumps and 96 further 5,000-link lists.
- A million formula comparisons detected all 10,000 deliberately changed operators. The simulated two-million-cell grid ending at XFD1048576 checked the color of every cell and verified one write per cell. A separate sparse case placed values at A1 and XFD1048576 without reading the empty rectangle.
- Peak retained Node heap for 100 successive 1,500-link views fell from 39.04 MiB to 2.96 MiB with all 100 return addresses available. In a separate repeated workload the post-collection heap grew by 0.15–0.16 MiB across two runs. These figures describe the test process. They cannot establish how much memory Excel or WebKit will use.
- WebKit and Chromium checks cover an 8,192-character formula with 198 links, independent scrolling, both appearances, narrow widths, keyboard navigation, Escape, focus, settings and 100 extra open-and-close sessions per engine.
- The native suite includes 10,000 grid layouts, gaps, frozen headers, window placement, Liquid Glass controls, focus handling and keyboard cleanup. The package test also checks both architectures, startup, loopback HTTPS, isolated setup and removal. See [signing and release verification](MAC-DIRECT.md#sign-and-notarize-the-installer).

Run `FT_IDLE_STRESS=1 npm run test:browser` to exercise the real 90-second preview lifetime without accelerating the clock. With `FT_IDLE_STRESS=1 npm run test:pkg -- --browser`, the same check uses the extracted pane. It waits once for Excel’s tagged rules and once for the local Mac color lease. Each check requires cleanup with the same selected cell and automatic resumption on the next arrow. The Office host and local renderer are simulated. The packaged WebKit and Chromium runs each cleared both previews after 90.1 seconds and issued 100 local lease messages during the second interval.

#### Shared pane memory and layout

Run `CHROMIUM_EXECUTABLE="/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" FT_BROWSER_MEMORY=1 FT_BROWSER_STRESS=1 npm run test:browser` for the extended run. Omit `FT_BROWSER_STRESS` for a 660-session version. This starts an isolated Chromium process with explicit garbage collection for the measurement. The workbook and Office events are simulated. All local pages load from the test server, and the Office script is supplied by the test.

The extended run against the signed package reused one pane for 3,600 trace sessions. The fixture alternated precedents, dependents, a spill, a 100-row expanded group, repeated formula terms and cross-sheet links. After every trace the test checked the restored selection and the absence of preview rules. After each 60-session batch it checked weak references to retired row elements. All 68,400 observed row elements were released. Collected JavaScript heap grew by 0.33 MiB from the first to the last batch and stayed between 2.75 and 2.81 MiB after the first 600 sessions. This result covers the Chromium page only. It cannot diagnose a Mac freeze or rule out leaks in Excel, WebKit, AppKit or WindowServer.

With `TRACE_VISUAL_DIR` set to a scratch directory, `npm run test:browser` also writes screenshots from the synthetic host. In 62 WebKit layouts the test found no clipped sample values, menu overlap or horizontal page overflow. These layouts include the longer **Clear colors** button. In the smallest floating window the full save warning is in the tooltip when abbreviated. The extended browser suite checks 16 more combinations of the map legend, unique-only filter, appearance, scrolling and reset controls per engine.

#### Repeated helper startup

After building a Mac package, run `npm run test:pkg -- --browser --stress`. For a signed release with its ticket attached, add `--release`. The extra workload uses the extracted app’s own Node binary, a temporary home, a mock Keychain and an ephemeral loopback port. It cycles 20 times with four concurrent readers and compares all 2,200 responses with the original assets. On the final stapled package the test process held 15 descriptors at each sample after shutdown. Heap use after garbage collection increased by 0.22 MiB. Over a separate two-second idle sample the helper used 0.08% of a core and resident memory stayed at 103.3 MiB. The check observed one initial mock approval, no lingering listener and no extra prompt across restarts. Actual user prompts still depend on macOS policy and signing continuity.

#### Installed Mac build

Apple accepted the signed 1.0.0 package and the ticket was attached. Gatekeeper accepted the completed package and its extracted application. The package installed over 0.3.8 for the current user without quitting Excel. The app reused the existing localhost key, **Check connection** passed and the Excel pane reported **Formula Trace 1.0.0**. A new installation can still need authorization.

The first **Control+Q** on the installer's sample showed 150 and 100 in the floating window. Down, Right, Down and Up reached Cash Flow!B4, expanded B2 and B3 without arrows, selected B2 (200) and returned to B4. Escape in the trace restored Summary!B2. **Control+Shift+Q** showed both dependents (0.50x and Pass) without arrows. Immediate Escape in the floating window also closed the trace.

After a click in the grid, the status changed to **Grid selection · Esc returns**. Down moved A5 to A6. App-directed Escape sent to Excel stayed on A6. Escape sent to the floating window restored B2. These automated events do not exercise the physical system hotkey. The previous physical-keyboard checks are recorded below. A fresh physical grid Escape check remains open. The **Return** control in the floating footer and **Control+Option+B** provide alternative routes.

#### Formula Map in the isolated Office host

WebKit and Chromium ran the signed package’s pane against the same 24-cell pattern used below. The keyboard shortcut mapped all 24 cells. The ribbon removed the map from a reloaded copy of the simulated host’s rule list. The pane mapped four cells in unique-only mode, then all 48 cells with blanks enabled. Escape during a held write rolled back the map and left the original rule intact. The browser test checks a serialized copy of the rules. Saving and reopening an actual Excel file requires the separate desktop check below.

A simulated sync failure during the third batch of a 24,001-cell map left only the original rule. Both remapping and clearing then succeeded. The requested font and fill colors met a contrast ratio of at least 4.5 to 1 in 512 custom palette cases. A host can apply its own selection shade over these colors.

#### Formula Map in desktop Excel

The category comparison follows [Arixcel’s public guide](https://www.arixcel.com/explorer/functions/map). Formula Trace maps the active worksheet only. The test deliberately puts an exception in E5 of a D4:F6 copy pattern. Its left and upper neighbors are consistent with a copied multiplication. The exception uses addition. The first formula in a block also has no matching predecessor.

1. Run `python3 -B tests/map-fixture.py` and open only the generated synthetic file. Confirm the pink E5 and F8, the purple conditional rule on row 6 and the validated whole-number input B5.
2. Press **Control+Shift+M**. If Excel asks which command to use, select **FormulaMap (Formula Trace)**. With the default palette, expect 24 colored cells including gold E5, green F5, blue E6 and taupe F6. Check legibility over existing fills.
3. With the map on, save and close this disposable copy. Run `python3 -B tests/map-fixture.py "PATH" mapped` to verify each address, its stored color and the original styles, conditional rule and validation.
4. Reopen the same copy and press **Control+Shift+M** again. Save and close it and run `python3 -B tests/map-fixture.py "PATH" clear`. All added rules should be gone.
5. Under **Map colors**, enable **Show only unique formulas** and disable **Analyze unique formulas**. The only colored cells should be D4, E5, D8 and E8. Save a test copy for the `unique` check and clear the map.
6. Enable **Analyze unique formulas**, disable **Show only unique formulas** and enable **Empty cell**. Apply the map again. The entire A1:F8 rectangle should be colored. Clear the map and return **Empty cell** to its original setting.

The installed 1.0.0 release passed the 24-cell save, close, reopen and remove test in desktop Excel. Saved XML confirmed the copied directions, changed operator, readable font colors, validation and original format rule. The map's priority was higher than the existing rule on every overlapping cell. Excel can interleave unrelated ranges when it saves. A negative control promoting the old rule above the map on D4:F6 triggered the intended failure. The right pane's unique-only mode and the ribbon's optional blank-cell mode also passed saved-file checks for exactly 4 and 48 cells respectively. Run the same checker with `unique` or `blanks` for these two states.

### 0.3.8 release checks

Run `python3 tests/make-preview-fixture.py` to make a disposable copy in `.trace-checks`. It uses only the repository’s synthetic Mac sample. The active cell is Summary!R35 at 75% zoom with frozen rows and columns and a scrolled viewport.

1. Start **Explore Formula**. Check that the pink starting cell stays in view. Preview M33 and N34. Each should select exactly M33:N35. Press Enter from N34 to land on N34, then return to R35 for the following tests.
2. Check the automatic pink source and blue reference, then preview P28:Q29. Exactly four cells should turn blue, and M33 should have its original pink fill. Choose **Clear colors** and verify the original fills, borders and conditional formatting. Repeat with dependents in green.
3. Preview T36:U38. Verify that rows 36–38 and columns T–U appear. Move up and check that both groups collapse. Repeat with Escape and with a click in a visible cell.
4. Follow Cash Flow!B4. The hidden sheet should appear, then disappear when moving to Debt!B4. Escape should return to Summary!R35. Check the original formatting.
5. Repeat in the floating window. In one disposable sample, save only after closing the trace. Check the XML for original rules, formatting and hidden state, and no preview rule. Leave other workbooks untouched.

The 0.3.7 baseline on this sample displayed **Excel selection only** at R35, M33, N34, P28:Q29 and T36:U38. Excel moved the name box to T36 while the outline details stayed collapsed. The automated Office host covers selection changes, protected and filtered cases, rollback after a partial failure, restoring a hidden sheet, Escape, worksheet clicks, and native host close. Keep these results separate from live add-in checks.

After saving the disposable copy in Excel, run `python3 tests/check-preview-fixture.py "<generated path>"`. The checker only accepts the sample filename pattern under `.trace-checks`. It rejects any remaining preview tag anywhere in the workbook XML, checks the two original conditional formats and their order, and checks the five bold pink cells, blue borders, spill reference, source value, outlines and hidden sheet.

On desktop Excel for Mac, the 0.3.8 right-pane test followed M33 → N34 → P28:Q29, toggled colors, opened T36:U38, and followed the hidden Cash Flow sheet to Debt. Escape returned to R35. A second pass used Control+Q and H to select 16 cells across three rectangles, then selected P31 manually and pressed Escape. The saved file passed the XML checker after both passes. An earlier candidate left a blue rule on the spill. Excel's conditional format IDs represent collection priorities and can change. The repair checks a fresh collection for the unique formula tag after each deletion.

#### Automatic colors on a new workbook

Run `python3 -B tests/make-preview-fixture.py --blank-links` for step 2. After exiting the trace, save only this disposable sample, then run `python3 -B tests/check-preview-fixture.py --blank-links "PATH"` with the path printed by the generator. This checks that the formula, empty references and original formatting survived the round trip.

1. Create a new disposable blank workbook in desktop Excel with AutoSave off. Press **Control+Q** on the empty A1. The source alone should be pink and Excel should report no direct precedents. No click on the color control should be needed. Use **Escape** and confirm that A1 is unshaded.
2. In a disposable sample with `=D4+F7+SUM(H4:J5)` in B2, leave the eight referenced cells empty. Press **Control+Q** and navigate from the pink source to the two blue single cells and the six-cell blue block. Press **Enter** on D4, then **Control+Shift+Q** and **Down**. B2 should be green. Press **Escape** to return to D4.
3. **Clear colors** pauses the current trace. The next trace should start with colors on. Uncheck **Trace colors → Color cells automatically** and verify the next trace opens without a rule. Re-enable the checkbox and leave the sample at its opening selection.
4. Check that a hidden, preloaded add-in does not change the worksheet. Check that AutoSave, read-only and protected workbooks get no added rule. Verify no tagged rules remain after closing the trace.

In the signed 0.3.8 automatic-color build, the first Control+Q on a new, empty workbook shaded A1 pink. Escape cleared A1. Control+Shift+Q reported no direct dependents and also shaded A1. Clearing only paused the current trace. Turning off the checkbox kept the next trace unshaded, and re-enabling it restored the color. On the blank-link sample, desktop Excel showed blue for the six-cell block, pink for D4 and green for its dependent B2. The resaved file passed the blank-link XML check.

#### AutoSave and local Mac colors

Run the simulated Office host with AutoSave on. For desktop verification, open a fresh local disposable sample. Without Accessibility approval, check for Excel selection only. With approval, choose **Trace colors → Prefer local colors on this Mac even with AutoSave off**. This exercises the same Mac color renderer as AutoSave. In a local workbook, hidden ranges can still be revealed. Leave AutoSave unchanged throughout. Return the setting to its previous state when finished.

Open another fresh sample with the floating view selected. Record the available header count before the very first shortcut. Avoid scrolling, resizing or opening a pane to warm up the grid. Check that the first preview is visible, move to an array, switch apps, return, click a different cell and navigate again. Verify the underlying worksheet after saving the test copy. For real AutoSave, use a separate private synthetic sample and record the synchronization results separately.

1. At 75% zoom on the frozen sheet, press **Control+Q** on R35. Verify that the native translucent pink rectangle fits the source. Excel already shows a pink fill on the source in this fixture, so verify the overlay independently of the worksheet.
2. Use **Down** and **Right** to expand Links. Check F8:H11, J8:M11 and P28:Q29. In those three blocks each visible cell measures 50 × 11 points, so the three rectangles should measure 150 × 44, 200 × 44 and 100 × 22 points.
3. Trace M33 and N34 individually. Excel can write `M33#` in the Name Box for either selection. Both previews must cover M33:N35. Test AA8 and AD17, the legacy array and the large block. A rectangle must stop at the visible worksheet edge.
4. Move between visible and hidden-sheet references. Check that the old color disappears on a grid click, a workbook switch and **Escape**. Confirm Escape returns to R35 and restores the hidden sheet and groups. Use **Control+Shift+Q** from a precedent to check the green dependent.
5. Turn off the local test checkbox and close the trace. Save **only the disposable sample** and run the file checker. There should be no preview rules, and all original formatting and values must match.

**Observed in the signed 0.3.8 Mac preview.** The desktop test used the right pane and a local disposable `--overlap` workbook with the local display selected. Excel and the native highlight were captured separately. The source was pink, references were blue and the single dependent of Debt!B4 was green. Both M33 and N34 produced a 100 × 33 point rectangle. Both the 160-cell spill and the 320-cell block stopped above the tabs after fixing the final partly visible row. Escape restored the collapsed group and returned to R35.

After the trace closed, desktop Excel saved the disposable copy. The file checker verified all 512 extra cells, including the 262 shaded ones, all nine original conditional rules, borders, spill, hidden worksheet and row and column outlines. There were no tagged preview rules. The helper’s window does not appear in the workbook.

On a second, fresh `--blank-links` fixture, desktop Excel displayed local colors for B2, D4, F7 and H4:J5 in the right pane. With the floating window open, Down reached the same eight empty cells. Saving the disposable workbook during the local preview recorded only H4:J5 as the selection. The XML checker found the original formula, empty cells, no added styles or conditional formatting on those cells, and no drawing. After Escape, the saved selection was B2. The right pane and automatic color preference were restored.

When retesting, keep Excel or the floating explorer in front. The helper suppresses its windows over other apps. A background input driver can still move the Excel selection while local colors are suppressed. If Excel initially exposes no row and column headers, the preview waits for verified positions or uses the native selection. Do not infer cell positions from the zoom or the screen size.

The Mac panel test also changes views with an active local preview on Cash Flow!B4. It checks that the previous preview is released, the new view requests fresh coordinates for the same reference, and no formatting API is touched. Switching views after **Clear colors** must leave colors paused.

The signed update passed the same check in Excel for Mac on the blank-link sample. H4:J5 remained selected and the Mac helper reported visible local colors as the grid changed from nine visible columns to fifteen and back to nine. Repeating the switch after **Clear colors** kept shading paused. After Escape, the next Control+Q started with colors enabled. Enter kept D4, Control+Shift+Q found B2, and Escape in the floating window returned from F7 to B2. Saving after the final close left only B2 selected and passed the XML checks.

The [0.3.8 current-user installer](https://github.com/noahsilv/exceltracer/releases/download/v0.3.8/Formula-Trace-0.3.8.pkg) has SHA-256 `c957bf5659a250e5d47aefe55401a1fc6140b0631e280d6900af2b6e9ff8be6c`. Apple accepted the submission. The attached ticket validated and Gatekeeper accepted the package and installed app as Notarized Developer ID. All 97 unit tests passed. The extracted signed build passed both the WebKit and Chromium exercises with simulated Office APIs. The installed executable and signed resources matched the package. The existing localhost certificate and Accessibility approval continued to work.

**Final signed build in desktop Excel.** On three new frozen, scrolled samples at 75% zoom the first launch initially exposed no accessible column headers. The default AutoSave-off preview worked without them. In local-only mode the pane sometimes showed only Excel’s selection until headers became available. The helper reported a 100 × 33 point preview for M33:N35, consistent with Excel’s selection. The floating window reported local colors for R35, the spill and P28:Q29. Down opened T36:U38 and Up returned to P28:Q29. Docking restored local colors in the pane. Escape there returned to R35. With Excel in the background, a separate grid Escape did not return to R35. Control+Option+B did. This check does not establish physical-key behavior while another app has focus.

After restoring the right pane and the default color preferences, Control+Q opened with automatic shading again. All three files passed the saved-workbook checks for original formatting, groups, spill, hidden sheet, opening selection and absence of trace rules.

The simulated Office host exercised 300 AutoSave transitions without formatting writes. The preceding signed 0.3.8 candidate was checked separately in desktop Excel with a private synthetic OneDrive workbook and AutoSave visibly on. The helper reported local colors during the spill preview. The web view retained the original fills during the desktop preview. The desktop capture records Excel separately from the native color window, so it cannot by itself prove pixel alignment.

**OneDrive check.** Generate a sample with `python3 -B tests/make-preview-fixture.py --autosave`. In Excel for the web enter `768492` in I10 during a Mac trace. For a second pass enter `768493` in I11. Save a copy of the synced file under the generated filename in `.trace-checks` and run `python3 -B tests/check-preview-fixture.py --synced "<path>"`. The checker requires I10 and reports I11 separately.

Both edits appeared in desktop Excel after closing and reopening the sample. Neither arrived in the open desktop grid during the observation period, so live coauthoring was unverified. The synced workbook retained the spill, four original fills, seven unfilled cells, fonts, borders, both conditional rules and the existing drawing. No preview rule was present. Excel saved an add-in reference, and the web version showed an add-in availability warning.

#### Array and shading stress test

Run `python3 -B tests/make-preview-fixture.py --stress` to generate a formula with twelve references and five existing conditional formats. Use `--overlap` instead to add a cell-value rule, data bars, a color scale and a three-arrow icon set. Run `python3 -B tests/check-preview-fixture.py "<generated path>"` before opening the disposable copy and again after closing the trace and saving it in Excel. Keep AutoSave off in the sample.

| Range | Expected behavior |
| --- | --- |
| F8:H11 | All 12 dark cells start with white bold text. Preview text should be legible. Clearing restores the green background and white text. |
| J8:M11 | Eight of 16 cells have base fills. Verify patterns, theme colors, custom number formats, the stop-if-true rule and overlapping conditions after clearing. |
| M33 and N34 | Both references select the six-cell spill. Enter on N34 keeps that individual cell. |
| T36:V39 | Hidden rows and columns appear. Leave the range and check the collapsed outline indicators, including the separate group at rows 44–45. |
| AA8 and AD17 | Both references select AA8:AH27, a 160-cell spill with 80 shaded cells. Check the red conditional text and the color scale after clearing. |
| Y30:Z31 | The explicit four-cell legacy array range has two shaded cells. Check its array formula and dimensions. |
| C55:J94 | The 320-cell block has 160 shaded cells. Verify the original colors, data bars and icons after clearing. |

Navigate down and back up across the spills, ranges, hidden worksheet and visible worksheet. Use **Left** to collapse a range before stepping past its children. From the root press **H**. The ten links on Summary cover eight distinct areas because two pairs of links land in the same spills. Toggle **H**, then use **Escape**. Save only the disposable workbook with the trace closed and R35 selected. The XML check compares the rule order, scopes and styles because Excel may renumber priorities and style identifiers on save.

The first five-rule desktop run passed 35 navigation and highlight key presses, including a grouped preview and Escape. The saved sample retained all 512 additional values and their original formats, including 262 shaded cells. No tagged preview rule remained. The exercise identified two presentation issues in the early build. White text was hard to read on light fills and multiple references to the same spill inflated the area count.

The earlier manual-color build of the signed 0.3.8 preview was then tested in desktop Excel with the nine-rule sample. **H** showed eight distinct areas for ten links. Temporary dark text was readable and clearing the preview restored the white text, original fills, red conditional text, data bars, icons and gradient. **Enter** from the spill landed on AD17. **Control+Shift+Q** on AD17 found R35 as its one dependent and previewed it in green. Pressing **Escape** from the originally hidden pink cell U37 returned to R35 with the outline collapsed. Reopening after docking remembered the right pane.

The saved sample passed the XML checker three times, after a workbook switch, after individual hidden-cell navigation and after switching views. All nine rules retained their scopes, order, conditions and appearance. Excel renumbered priority identifiers. The test checks relative priority. A separate validation exercise rejected 13 deliberately damaged in-memory copies, including a stale tag on a different worksheet.

The signed WebKit and Chromium tests covered the floating window’s color control with the simulated Office host. On the desktop, switching views kept the spill selected. Automation exposed the app’s Settings window on the last floating-window pass, so that pass did not verify clicking the color button in the floating window itself.

The automated Office host also exercises 1,200 color transitions, including rejected writes and oversized selections, and 200 cycles of temporary spill, outline and worksheet visibility changes. These are separate from desktop Excel testing.

### 0.3.7 Native Liquid Glass and signed installer

The floating explorer and Settings use native AppKit glass in the title bar on macOS 26 and later. The Mac tests exercised the toolbar, all four visibility choices, both appearances, solid content backgrounds and the standard fallback. Both executable slices import `NSGlassEffectView`, `NSToolbar` and `NSPopUpButton`. Excel’s web sidebar uses the host’s web view.

All 67 unit tests passed. WebKit and Chromium each passed 48 layout checks with no horizontal overflow, clipped values or overlapping controls. Tests covered 8,192-character formulas, 198 references, independent scrolling, row expansion, value alignment, cross-sheet navigation, Escape, focus and temporary shading. Browser tests use a simulated Office host.

Apple accepted the signed package. Its stapled ticket validated, and Gatekeeper accepted the installer and the extracted app as Notarized Developer ID. The distribution exposes only `CurrentUserHomeDirectory`, with one app and no install scripts. The signed package passed the native and WebKit checks. The installed app matched the signed payload and the original localhost certificate stayed unchanged. After approval of the existing key, **Check connection**, all 17 served asset comparisons and silent startup preflight passed. **Open at login** and the selected icon preference survived the upgrade.

Apple’s submission log matched the installer’s SHA-256 before stapling and reported zero issues. The public checksum below covers the stapled package. The npm audit found no known vulnerabilities. The native launcher and its bundled Node runtime carry the same Developer ID team and hardened runtime. Only Node has the JIT entitlement.

The live Excel focus check ended when the active workbook changed. The automated shortcut results above do not establish a fresh physical keyboard test in 0.3.7.

| 0.3.7 artifact | SHA-256 |
| --- | --- |
| [Signed and notarized installer](https://github.com/noahsilv/exceltracer/releases/download/v0.3.7/Formula-Trace-0.3.7.pkg) | `d28d82dec828cca8c4d80a3909c84118289968f448d083bcba65214fec37da6e` |
| Local unsigned test package | `3a5aca8b1702d2c29fd9b7764939a20cb986b26ff2c962ab3f693fc5725567c9` |
| Local development ZIP | `57c03ca433aeecf0064d0c818a52bcbe4808cf9d04346e46f53417360fa5999b` |

### 0.3.6 Mac menu bar icon

The per-user installer upgraded 0.3.5 with Excel left running. The installed app matched the extracted package. The settings picker showed all four options and defaulted to **While Excel is open**. **Open at login** remained enabled. After macOS approved the existing saved key, **Check connection** and the silent startup check both passed. The certificate stayed unchanged. One helper served the two loopback addresses and all 17 checked HTTPS assets matched the installed files. The last-Excel-quit check used simulated notifications to avoid closing workbooks.

The Mac settings window has a **Menu bar icon** picker next to the login settings and a separate **Quit Formula Trace** button. The status menu still has its original two commands. Opening Formula Trace again in Finder brings back the settings window when the icon is hidden. This setting affects only the icon.

The native test uses a real AppKit picker, a disposable preference domain and simulated workspace notifications. It checks a launch without Excel, a launch with Excel open, switching apps, multiple Excel instances, quitting the last instance, wake, session resume and restoring the saved preference. Repeated foreground changes in **While Excel is open** trigger no additional running-app checks. **When Excel is in front** follows focus. **Always** and **Never** ignore focus changes. The test leaves the user's login items and Excel sessions alone.

Three consecutive native runs passed. The offscreen WebKit test uses a separate notification center to keep live app switches from reaching its synthetic workbook. The settings view was checked in light and dark at 576 × 575 points. Setting `TRACE_VISUAL_DIR` to an existing output folder during `npm run test:pkg` also captures the offscreen settings window with synthetic labels in both appearances.

All 67 unit tests passed. The extracted package passed the isolated setup, HTTPS, restart and removal checks. WebKit and Chromium each passed 48 measured layouts with no clipped values, overlapping controls or horizontal overflow. The browser tests use simulated Excel data. The ZIP contains the same package, its checksum and the updated instructions.

| Locally verified 0.3.6 candidate | SHA-256 |
| --- | --- |
| `Formula-Trace-0.3.6-macos-universal-unsigned.pkg` | `62f134f3c106971aafa5bf273fcf1f2f03b8b6b21902dca7a2d106be90c09084` |
| `Formula-Trace-0.3.6-mac-share.zip` | `9e414c87499da9d47a2ee998c4a3a2293cfcb24970f6d6282230ba0a54d13d78` |

### 0.3.5 Mac results

The per-user installer upgraded 0.3.4 without restarting Excel. The installed executable and pane files matched the extracted package. The existing certificate was unchanged. After approval of its saved key, the app passed Check connection and the silent startup test. A single helper served both loopback addresses. The 17 tested HTTPS assets matched the installed copies, and the native Mac stylesheet matched the installer.

In a fresh copy of the sample, Control+Shift+Q was the first shortcut. The floating window showed Cash Flow!B7 (0.50x) and Debt!B7 (Pass) without arrows. **Explore Formula** on Excel’s ribbon opened the right pane. Switching to Precedents brought back expansion arrows beside 150 and 100. **Keyboard shortcuts** showed Formula Trace 0.3.5. The Map button cleared Excel’s information icon and the values lined up with the right edge of the Value heading.

Right on Cash Flow!B4 opened B2 (200) and B3 (50) without arrows. Right on 50 kept the selection and reported no direct precedents. Up selected 200. Escape dismissed the pane and returned to Summary!B2. Control+Q reopened the pane with both B4 arrows. On a second switch from the floating window to the ribbon, Close worked as the very first click. After switching back to Floating window, Down, Right, Down reached Cash Flow!B2. Escape returned to Summary!B2 and dismissed the trace.

These checks used desktop Excel and automated keys. The physical grid-focus test is recorded under 0.3.3. The full-length formula was checked in desktop Excel with 0.3.4 and in the packaged WebKit views with 0.3.5.

The simulated host reproduces a missing visibility callback and a stale hidden flag. The test failed on 0.3.4. It also exercises the explicit docking menu, the first interaction in the reopened pane and a shortcut sent to a fresh hidden runtime. The last case must open only one floating window and never focus the hidden pane.

All 67 unit tests passed on the Mac. Both WebKit from the unpacked installer and Chromium from the project passed the ribbon regression, Escape, Close and long-formula checks. Each run produced 63 synthetic screenshots and measured 48 layouts. Value edges and text baselines matched. The largest measured shift of a disclosure arrow was under 0.01 CSS pixels. There were no clipped test values, cut controls, information-button overlaps or horizontal overflows. In the narrowest view a long address retains its cell suffix.

The packaged Mac app passed isolated setup, loopback HTTPS, restart and removal. Native checks covered the title bar, nonactivating cell shading and an embedded WebView with 8,192 characters. The sharing ZIP contained the verified package, checksum and setup instructions.

| Locally verified 0.3.5 candidate | SHA-256 |
| --- | --- |
| `Formula-Trace-0.3.5-macos-universal-unsigned.pkg` | `08072ee96d9fe14bd7eaf84de95bdef0c474c77e4a4760985784ebd532c4b5cc` |
| `Formula-Trace-0.3.5-mac-share.zip` | `3ce7562fdae8d203134da75bd5aaf0a347bbf24372e9500c6658cb90f63c291f` |

### 0.3.4 Mac results

On the Mac, installation matched the package. The existing certificate stayed unchanged, the silent key reuse check passed, and the 17 served files and local Mac stylesheet matched. Real Excel displayed version 0.3.4. The floating view showed 150 and 100 with arrows. Expanding 150 displayed 200 and 50 with no arrows. Right on 50 preserved its selection. Control+Shift+Q displayed 0.50x and Pass without arrows. Escape restored Summary!B2.

Choosing Right pane in the Mac window also passed switching direction, expanding, closing and reopening. Opening the pane separately from the ribbon while a floating trace already existed left it without two valid arrows and with an unresponsive Close button. In a short pane Excel’s own information button covered Map. These observations prompted the 0.3.5 checks.

In real Excel the 8,192-character sample opened in the sidebar with 198 inputs grouped into A1:A198. Expanding the group and paging forward selected A99. Scrolling the list to its end kept A99 selected. Selecting A198 revealed the highlighted final argument in the source formula and a separate formula for A198. Up and Down moved between A197 and A198. Escape closed the sidebar and returned to Summary!B2 (19,701). The original pink fills and bold text were intact. The disposable workbook’s file checksum was unchanged after closing without saving.

The list shows disclosure arrows for actual children in the current view. For ordinary references the app asks Excel for the number of direct links. Formula tree also reads the current cell’s formula to identify expression components. Constants without links, pending checks and circular returns have no disclosure control. A cell such as `=1/8` has no precedents, yet the expression view can expand the division. A failed count leaves the arrow hidden and Right can retry.

All 67 unit tests passed on the Mac. WebKit and Chromium each rendered 63 synthetic views covering the sidebar, floating Mac window and Office dialog. Across 48 measured layouts in each engine, the right edges of the values and header matched, as did the vertical centers of the reference and value text. The counts of clipped test values, cut controls and horizontal overflows were all zero. Test values included percentages, parenthesized negatives, thousands separators and accounting spaces. These measurements cover the tested text, fonts and sizes.

With a simulated slow count held open, Down reached Cash Flow!B4 and Escape restored Summary!B2 before the result was released. A 103-cell group checked the visible rows, reused previously checked cells on return and checked B99 when its page appeared. The simulated Mac window paused discovery while hidden, resumed at the current rows and kept the selected worksheet cell. The extracted package passed the WebKit suite, isolated setup and removal, the native AppKit window checks and the comparison of the ZIP against its package. The native test uses the real embedded WebView with synthetic data.

| Locally verified 0.3.4 candidate | SHA-256 |
| --- | --- |
| `Formula-Trace-0.3.4-macos-universal-unsigned.pkg` | `0f20eb9c7bb37d703abe838d438219d5328ed8a3ac73af54ae540c09bfbf297e` |
| `Formula-Trace-0.3.4-mac-share.zip` | `b9b5c807a221e90d056e1f576acc243ee75de41f90158386f1d46a73a7546c9a` |

Run `TRACE_VISUAL_DIR=.trace-checks/visuals npm run test:browser` to save synthetic add-in images and numeric layout measurements. This captures only the headless renderer. Use `python3 tests/make-long-fixture.py` to create a disposable copy of the repository sample in `.trace-checks`. Its Summary!B2 contains 8,192 characters with 198 references on a 31-character worksheet name. The source, first and final input have the original pink, bold example style. The sum is 19,701. Confirm the final input shows its own formula, Escape returns to B2 and the styles remain in place.

### 0.3.3 Mac focus and long formulas

The 0.3.2 first-launch failure reproduced on disposable copies of the repository sample. The trace became active, the separate shading application became frontmost, and the explorer disappeared. The explorer returned after the shading app’s five-second idle timeout. The new packaged path sends short-lived geometry to the existing app instead. A second test held the shared runtime module until an Office shortcut was already queued. The hidden pane issued two focus calls before the fix and none afterward.

- Run `npm test` for command isolation, expired and superseded tint requests, large formula spans, reference grouping, navigation and cleanup.
- Run `npm run test:browser` for real WebKit keyboard and layout checks with a simulated Office host. The 8,192-character case covers 198 links on a sheet with a 31-character name, a long formula on the final cell, a second page, separate scrolling, resizing, Up, Home and Escape in all three renderers. The tests fail if a trace accesses the simulated cell formatting or conditional formats.
- On macOS, run `npm run package:mac` and `npm run test:pkg -- --browser`. The extracted app must contain no separate TraceOverlay executable. The native tests check the passive panel flags and exercise the embedded WebKit view without an Excel workbook.
- Follow [Mac release acceptance](MAC-DIRECT.md#release-acceptance-on-a-permitted-test-mac) for the first real shortcut in two fresh copies, including a break longer than the previous idle timeout. A browser test alone cannot verify macOS focus.

On macOS 27.2 all 64 unit tests passed, including the Swift type check. Both the source and extracted package passed the WebKit suite. The embedded AppKit panel passed its long-formula rendering, key handling and upper-right placement checks. The title bar retained regular Liquid Glass at minimum, default and enlarged sizes. The nonactivating tint panels rejected key and main window status. An isolated two-second idle sample used 0.05% of one core and 81.9 MiB of resident memory at both ends. This sample measures the test helper only.

The same source passed both WebKit and Chromium off the Mac. The 1,200-term sum retained all 1,200 source spans. A comparison of 600 generated range and worksheet combinations found no change in the links matched by the faster reference lookup. Across 4,000 simulated tint sessions the local bridge left no active timers.

| Locally verified 0.3.3 candidate | SHA-256 |
| --- | --- |
| `Formula-Trace-0.3.3-macos-universal-unsigned.pkg` | `5fc62be4c91d04672610211588f311d7bf495964c6bbd5a4574e3c014c6f20e2` |
| `Formula-Trace-0.3.3-mac-share.zip` | `8714ef3a1304af086a88aedc34280b8ab5f4d81802699ca2c8ff2633b48d1f71` |

The current-user installation was upgraded from 0.3.2. The executable matched the extracted package. Seven files served to Excel matched the installed and packaged copies, and the silent startup check could reuse the saved localhost identity after approval. One process listened only on the two loopback addresses.

In desktop Excel on Mac, the sidebar showed the two expected precedents. Switching to Floating window persisted across fresh sample copies. The first Control+Q in a fresh copy held the panel open for 30 seconds until Escape. Down, Down and Up selected Cash Flow!B4 (150), Debt!B4 (100) and Cash Flow!B4. Escape closed the trace and restored Summary!B2. The first Control+Shift+Q in another fresh copy kept both dependents visible for nearly eight seconds until Escape. Cash Flow!B7 showed 0.50x and Debt!B7 showed Pass. The physical keyboard check confirmed that clicking A5 and pressing Down reached A6, then Escape restored B2. A programmatic key directed to background Excel cannot establish this result, because macOS can leave focus on the trace.

The 0.3.2 installer checks and live Excel results below describe that earlier release.

### 0.3.2 Mac title bar

The earlier Mac toolbar used automatic material behind individual controls on a solid title bar. The 0.3.2 build uses a regular AppKit `NSGlassEffectView` across the full title bar on macOS 26 or later, retaining a solid content surface and the standard toolbar fallback. An isolated panel on macOS 27.2 showed a blurred colored synthetic header through the new material in both appearances. A standard title bar stayed gray over the same colors.

All 59 tests passed. The native test checked the toolbar commands, local Escape handling and placement of the glass from the upper window edge to the exact start of the table area at three window sizes. Source and packaged WebKit checks exercised both directions, grid focus and Escape in a simulated Excel host. Package checks verified the Intel and Apple silicon binaries, app contents, sharing ZIP, HTTPS, restart and cleanup. The idle helper sample measured 0.05% of one CPU core and 80.0 MiB RSS over two seconds.

| Locally verified 0.3.2 build | SHA-256 |
| --- | --- |
| Universal installer | `f9c77fbc6fd64b2e4229dcc258ec84cb1bfa56032e6e43473442bec82e3b4001` |
| Sharing ZIP | `4601bf23fe010bd8a46dd6d32d65247c95cdbdf76ca3c177ff870cbb9a302d6f` |

The current-user installation was upgraded from 0.3.1. Its binary matches the extracted installer. The localhost certificate fingerprint remained unchanged. After macOS authorization the installed app served 0.3.2, all four checked files matched the bundled copies, and the non-interactive key reuse check passed. The running app displayed the floating window and the user confirmed the update worked. The physical Escape checks below apply to version 0.3.0.

### 0.3.1 Mac toolbar

On December 15, 2026, all 59 tests passed on macOS 27.2. Both the source and extracted installer passed the WebKit suite. The extracted installer passed the universal binary, ZIP, contents, launch, loopback HTTPS, restart and removal checks. The helper used 0.05% of a CPU core in a two-second idle check, with RSS unchanged at 79.4 MiB. This is a smoke test only.

In a separate packaged WebKit check with synthetic values, the visible row stayed in the viewport on row 100 with a long formula and the minimum window size. The lowest contrast in 11 text samples from the formula strip, table and footer was 7.51 to 1 in light appearance and 6.25 to 1 in dark appearance. These checks exclude the macOS-composited toolbar and workbook cells.

| Locally verified 0.3.1 build | SHA-256 |
| --- | --- |
| Universal installer | `4350ccd0e671631fefb56d9aaf7f4c0d84da99291dd7d54d978fb84ea35d0280` |
| Sharing ZIP | `503c8e9a606932322e5fc711bea86135da5dede4a85fbd85178ea7bf5ad5ba4d` |

The per-user installation was upgraded from 0.3.0 to 0.3.1 without restarting Excel. The installed executable and embedded assets matched the extracted package. After macOS authorization the original localhost certificate still verified, the served pane, dialog and shortcuts matched the installed files, and the read-only startup check passed without prompting. The live floating window exposed both direction controls, the view and actions menus, the reference table, Keep and Return. Keyboard checks for this build used isolated AppKit and WebKit tests. A live physical keyboard retest is still outstanding.

The toolbar test dispatches actions within an offscreen AppKit panel. It checks the direction buttons, enabled and checked menu states, view switching, and delivery of one Escape action. It uses a local, nonpersistent WKWebView with no external scripts. The normal window measures 580 × 232 points including the toolbar on macOS 27.2.

The WebKit integration test uses the packaged window styles and a simulated Excel host. It checks the 464 × 250 content area and the 464 × 160 minimum in light and dark appearance, grouped navigation, both directions, Enter, Escape after a worksheet click, and cleanup. The undocked Office dialog retains its separate tests.

For a physical check use a fresh copy of the sample. Start in Summary!B2. Check both directions, the sidebar and ellipsis menus, the selected formula and values. Reopen the trace, click A5 and press Down, then Escape. Verify A6 was reached and B2 was restored. Completed checks for 0.3.0 below refer to that build.

### 0.3.0 unsigned Mac preview

The Mac app has its own isolated verification path. `npm run test:pkg` expands the current-user package, checks both binary architectures, app integrity, the installer domain, sharing ZIP and file allowlist, then runs the extracted app’s native entry point with `--diagnose`. This creates a temporary home, uses an in-memory key vault, validates a new localhost leaf with Apple’s certificate verifier and an explicit temporary trust anchor, checks HTML, JavaScript and shortcuts over both loopback addresses, reopens the saved identity and removes it. Neither trust nor login registration is added to the user profile. A separate compile-time test checks the setup window offscreen. With Playwright WebKit installed, use `npm run test:pkg -- --browser` to run the keyboard suite against the extracted app’s own HTTPS helper after a simulated sign-in.

The lifecycle tests cover a busy IPv4 or IPv6 listener, an invalid host or origin, rollback after a denied approval, revoked trust, clock skew, expiry, inaccessible or mismatched keys, precise cleanup retry, automatic restart without accessing Excel’s folder, unrelated manifests, protected paths and replacement files with the same bytes. They also check shutdown during startup and idle highlight-helper cleanup. The Excel UI regression suite uses a simulated Office host in WebKit. A second WebKit page receives only Office dialog messages. It checks row navigation, expansion, switching between layouts, restoring a saved preference, origin filtering, Escape after a worksheet click, Enter, the window close button and recovery when a dialog cannot open.

**Automated checks.** All 59 unit and integration tests passed locally. The same WebKit trace, Office dialog and Mac panel exercises passed against the extracted app. The 580 × 195 point test verifies the three sample rows, controls, local message channel, keyboard, immediate Escape, repeated clicks in the grid, same-cell selection, no requests to take focus from the grid, rapid clicks during pending reads, rejected reads while editing, Control+Shift+Q, Enter and return, tint pause and cleanup, workbook switch and zero worksheet format access. The AppKit test delivers a local Escape press and release to its own offscreen window, requires one dismissal, passes a synthetic formula containing markup as text, checks its nonpersistent store and tests upper-right placement for primary, offset and partly offscreen windows. Native eligibility tests reject hidden windows, a different workbook, expired readiness, blocked windows and unknown shortcut IDs. The panel bridge rejects invalid origins and stale tokens, bounds its action queue and closes a disconnected session.

**Resource check.** The extracted helper test process used 0.05% of one CPU core during a two-second idle sample, with RSS unchanged at 79.6 MiB on the final package. An isolated run opened and closed 80 panel sessions with 100 synthetic rows each. The test exercised 960 readiness exchanges, including busy replies, late callbacks and an outstanding request on close. No requests to reclaim focus were forwarded. No bridge timers remained after each close. Post-collection JavaScript heap measurements at 20-session intervals were 5.27, 5.17, 5.17 and 5.17 MiB. These short checks cover the helper and relay. They cannot rule out leaks in native windows, WebKit, Excel or macOS.

**Installed build.** The 0.3.0 Grid Escape package was installed for the current user on macOS 27.2 with Excel 16.115.3 and an existing Finder-installed manifest. The installed launcher matched the tested package byte for byte. The app’s **Check connection** and Apple’s TLS verifier accepted the same saved localhost certificate. The listeners were limited to 127.0.0.1 and ::1. The served pane, floating view, bridge and shortcuts matched the tested build. Open at login remained enabled. An isolated check fed fabricated shortcut IDs into the Carbon callback. It accepted one matching ID and rejected stale, duplicate and foreign IDs without registering a shortcut or sending keystrokes.

**Earlier 0.3.0 build, before Grid Escape.** These results used app-directed keyboard input and disposable samples. They do not establish that a physical keyboard delivered Escape.

| Test | Observed result |
| --- | --- |
| Control+Q in the right pane | Summary!B2 showed Cash Flow!B4 (150) and Debt!B4 (100). Escape closed at B2. |
| Control+Shift+Q in the right pane | The two B7 dependents appeared. After clicking Summary!A5, Escape closed the pane and restored B2. |
| Switch to Floating window and press Escape before clicking a row | The compact Mac window had a focused row and closed at B2. The next Control+Shift+Q opened a floating trace with Cash Flow!B7 (0.50x) and Debt!B7 (Pass). |
| Click Summary!A5 and A7 with the floating trace open | The trace showed **Grid selection · Esc returns · Enter keeps**. One Escape returned to Summary!B2. |
| Down, Right, Down, Up in a floating precedent trace | Cash Flow!B4 opened in place to show B2 and B3. Down selected B2 and Up returned to B4. The trace reported **Cell color on**. |
| Click Cash Flow!B2, then the preformatted dark-green Cash Flow!B1 | The color indicator cleared on the manual selection. Escape returned across sheets to Summary!B2. |

**Physical keyboard regression.** In that earlier build a user found that physical Escape failed immediately and after a worksheet click. The floating trace also reclaimed focus from Excel. Targeted input had bypassed the failing route. The new Grid Escape build removes automatic refocusing after worksheet clicks and adds a temporary Mac shortcut.

**Verified with a physical keyboard on the installed Grid Escape build.** A tester opened the floating trace from Summary!B2 using Control+Q. An immediate Escape closed it and restored B2. On the second run the tester clicked A5, pressed Down and saw Excel select A6 with the trace still open. Escape closed the window and returned to B2 without clicking the trace. Both checks passed. The final installer was repackaged using this exact app. A recursive file comparison against the installed app and the original test payload found no differences.

**Release files**

| 0.3.0 preview 1 | SHA-256 |
| --- | --- |
| Sharing ZIP | `feff67e2788b8c34a191c350203e71d79351e7b8ac69939117aa5e0a3a1c51b1` |
| Universal package | `3dd56fc7a23146dd5d48f8e5eee9590ad82bf72511c3f1c180ed733f16ce1480` |

**Regression coverage.** A separate WebKit test models an unfocused floating window, checks the A5 and A6 selection changes and rejects both native and page-level attempts to reclaim the keyboard. Escape enters through the native relay. A stale close from the previous session must leave the next trace open. Automated tests also cover expired readiness and unknown shortcut IDs. The physical test above verifies the macOS input route.

**Approval and restart.** The updated app’s ad hoc signature required explicit approval for the existing Formula Trace localhost key. After approval, the installed app passed `--check-startup` and confirmed it could reuse the same identity silently. The previous preview had also been restarted successfully on this Mac. No fresh sign-in, clean-account install or removal was performed on the live Mac. The isolated package suite covers setup, restart and removal. Use the [clean test Mac checklist](MAC-DIRECT.md#release-acceptance-on-a-permitted-test-mac) to repeat those steps with real macOS permissions.

#### Repeat the live Excel test

1. Check the package checksum and install the verified build for the current user. If a signature change requires it, authorize only the existing Formula Trace localhost item. Confirm **Check connection** succeeds. Use a fresh copy from **Open sample in Excel**.
2. Select **Summary!B2**. Choose **Floating window**, then close and reopen with **Control+Q**. Without clicking the trace, press **Escape**. Confirm the window closes, Excel has keyboard focus, B2 is selected and the temporary color clears.
3. Open again. Press **Down**, **Right**, **Down**, **Up**. Check the Cash Flow branch, click two different worksheet cells, then press a worksheet arrow. Check that the selection moves in Excel while the window stays open. Press **Escape** without clicking the trace. Confirm that Summary!B2 returns with no tint and its original styling. Repeat by clicking the already selected cell once.
4. Check the two B7 dependents with **Control+Shift+Q**, then **Enter** to keep the destination. **Control+Option+B** returns to B2. Repeat the immediate and worksheet-click Escape cases after switching to **Right pane**.
5. Verify that switching applications hides the window and does not take focus back. Switch between two disposable sample windows. The first window’s trace must end without reactivating it. Reopen the same signed app normally and check for silent startup and the same certificate.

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
| Temporary color | On the disposable sample only, preview an already formatted block. Check **Color cells** and **Clear colors** and repeat with Escape. Save after cleanup and inspect the workbook for the original styles, conditional rule and value. Check that no temporary rule or shape remains. |
| Manual move | With a reference group highlighted, change sheets manually. Check that the tint clears and closing with Excel’s X respects your new selection. |
| Map and restore | On Map example compare C4 and D4 (copied formulas) with E4 (hardcoded). Record the categories and colors. Save with the map on, quit, reopen and remove it. E4 should retain its original pink fill and bold type. Repeat on grouped sheets and with pre-existing conditional formats. |
