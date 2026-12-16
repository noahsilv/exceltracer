# Formula Trace verification

The synthetic workbook was tested in Microsoft Excel for Mac 16.115.3. After choosing Formula Trace in the shortcut conflict prompts, Control+Q on Summary!B2 showed Cash Flow!B4 (150) and Debt!B4 (100). Control+Shift+Q showed the two B7 dependents (0.50x and Pass). Repeated arrow presses moved between sheets without a mouse. These observations cover this host and sample.

## Evidence and release checks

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

The WebKit integration test uses the packaged window styles and a simulated Excel host. It checks the 580 × 180 content area and the 480 × 160 minimum in light and dark appearance, grouped navigation, both directions, Enter, Escape after a worksheet click, and cleanup. The undocked Office dialog retains its separate tests.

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
| Temporary color | On a disposable Mac sample only, add a blue bottom border and a conditional font color rule to the existing pink, bold Map example!E4. Enter `=E4+B4+Debt!B4` in G6. Trace it, press H and check that E4 and B4 are highlighted. Save the copy while previewing, then press Escape. Reopen and inspect E4’s original formatting, rule and value. Check that no formatting rule or shape was created by tracing. |
| Manual move | With a reference group highlighted, change sheets manually. Check that the tint clears and closing with Excel’s X respects your new selection. |
| Map and restore | On Map example compare C4 and D4 (copied formulas) with E4 (hardcoded). Record the categories and colors. Save with the map on, quit, reopen and remove it. E4 should retain its original pink fill and bold type. Repeat on grouped sheets and with pre-existing conditional formats. |
