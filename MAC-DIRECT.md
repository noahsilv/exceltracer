# Formula Trace 1.0.5 for Mac

## Changes in the 1.0.5 source preview

The native floating window is the initial Mac view. A saved choice of the right pane takes priority. The WebView keeps the worksheet data in memory and sends only four relative column widths to persist a new layout. Both trace directions combine overlapping ranges per worksheet before showing a cell count. If combining them would require excessive fragmentation, the trace retains the original Excel areas. Whole rows and columns use the selection or local colors even when expressed as an explicit rectangle.

## Why the helper remains local

[Arixcel Explorer](https://www.arixcel.com/explorer/download) supports desktop Excel on Windows. Its public material describes the installed experience. It does not document the internal implementation in sufficient detail to assume it uses a particular runtime.

Formula Trace already has an Excel task pane, a shared Office runtime, ribbon actions, customizable shortcuts, a trace tree and in-grid previews. Microsoft requires an [HTTPS address for the pane](https://learn.microsoft.com/en-us/javascript/api/manifest/sourcelocation). This package serves the add-in from the Mac itself. No Formula Trace hosting account or external server is needed. Excel still loads [Microsoft’s Office.js library](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/referencing-the-javascript-api-for-office-library-from-its-cdn). Internet access to Microsoft may therefore be needed.

## Server-free .xlam evaluation

An Excel VBA add-in can be server-free. This small source-level probe shows what the built-in VBA dependency calls would give us. It has no network access, key bindings, file operations, formatting or automatic execution. It is excluded from the package. No VBA add-in was installed or run during the automated checks.

```vb
Option Explicit

Private Function ProbeAddress(ByVal source As Range, ByVal inputs As Boolean) As String
    Dim hits As Range
    On Error GoTo unavailable
    If inputs Then
        Set hits = source.DirectPrecedents
    Else
        Set hits = source.DirectDependents
    End If
    ProbeAddress = hits.Address(External:=True)
    Exit Function
unavailable:
    ProbeAddress = "No result from this active-sheet API"
End Function

Public Sub ProbeSelectedCell()
    Dim source As Range
    Set source = ActiveCell
    MsgBox "Inputs " & ProbeAddress(source, True) & vbCrLf & _
           "Dependents " & ProbeAddress(source, False)
End Sub
```

Microsoft limits [DirectPrecedents](https://learn.microsoft.com/en-us/office/vba/api/excel.range.directprecedents) and [DirectDependents](https://learn.microsoft.com/en-us/office/vba/api/excel.range.directdependents) to the active sheet. The synthetic workbook provides a concrete check.

| Active cell | Required result | Built-in VBA path |
| --- | --- | --- |
| Cash Flow!B4 | Cash Flow!B2 and B3 | The inputs are on the active sheet. |
| Summary!B2 | Cash Flow!B4 and Debt!B4 | Both inputs are outside the active sheet. |
| Summary!B2 | Cash Flow!B7 and Debt!B7 | Both dependents are outside the active sheet. |

A larger rewrite could parse formulas or navigate Excel’s auditing arrows. It would need to account for names, structured references, worksheet changes, preexisting arrows, grouped navigation and Escape. A VBA form would also need a replacement for the web pane and a way to draw disposable highlights without editing workbook formats. The Mac package keeps the tested Excel code and changes its startup and installation.

## What happens on this Mac

- The package installs only `~/Applications/Formula Trace.app`. Its [Installer domain](https://developer.apple.com/library/archive/documentation/DeveloperTools/Reference/DistributionDefinitionRef/Chapters/Distribution_XML_Ref.html) is `CurrentUserHomeDirectory`. The component path `/Applications` is relative to that domain. Both the system and arbitrary-volume destinations are disabled. Installation needs no administrator privileges and runs no scripts. The app uses Apple’s [SMAppService.mainApp](https://developer.apple.com/documentation/servicemanagement/smappservice/mainapp) for the optional login item. macOS controls approval. The app never rewrites Login Items after you turn it off.
- **Settings → Menu bar icon** defaults to **While Excel is open**. **When Excel is in front**, **Always** and **Never** are also available. The helper checks Excel’s bundle ID on startup and follows macOS workspace notifications for launch, termination, activation, wake and session changes. The setting is local to this account. Icon visibility never starts or stops HTTPS, alters login items, requests Accessibility access or activates Excel. Reopen Formula Trace in Finder to adjust the setting or quit while the icon is hidden.
- On macOS 26 and later the settings window and floating explorer use a unified `NSToolbar` over one regular `NSGlassEffectView` each. The system menu bar and menus use AppKit. The menu bar icon picker uses `NSButton.BezelStyle.glass`. AppKit handles the appearance of the remaining form controls. Text and rows use an opaque background. The Office.js sidebar runs in Excel’s web view. Older systems and accessibility fallbacks use standard window chrome.
- The packaged node process first binds 127.0.0.1 and ::1 on port 3000. It stops if either is occupied. The app never stops another process. A ready indication requires a TLS check of the local HTML, CSS, JavaScript and shortcuts on both addresses. **Check connection** also loads the exact packaged HTML with macOS’s standard TLS verification.
- Only explicit setup or renewal can request trust. The self-signed certificate is a non-CA TLS leaf for DNS localhost with a one-year lifetime, scoped to SSL and localhost in the user’s login Keychain. The private key is stored as a nonsynchronizing login Keychain item under the certificate fingerprint. During startup it travels over an anonymous pipe to the bundled runtime. The key never appears in a URL, process arguments, environment variables, log or project file.
- The public certificate and setup records live in `~/Library/Application Support/Formula Trace/Direct/`. The portable launcher’s older session certificate and receipt have separate names and lifetimes. An ordinary start checks the saved leaf, its dates, trust and the matching private key. The launcher suppresses interactive prompts during its own quiet login Keychain read. If these checks fail, the setup window explains the issue. The menu bar icon shows a warning the next time it is visible. **Authorize saved key** performs a single interactive read for this certificate and leaves the existing trust, Login Items and Excel registration unchanged. An update with a different ad hoc signature may require approval. The app never silently renews a certificate or retries in a loop.
- Setup looks for the standard Finder and add-in ID filenames in [Excel’s wef folder](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac). It keeps existing copies. Login reads the last setup result without accessing the Excel container. The setup status cannot prove that a particular workbook activated the add-in.
- The helper serves allowlisted pane files and relays floating window messages. Excel draws its own selection. When the user docks a floating trace, Formula Trace checks that the worksheet and area still match before scrolling a covered reference into view. Starting a trace applies short-lived conditional formatting by default in eligible workbooks with AutoSave off. Turn off automatic shading in the right pane under **Trace colors**. The installed helper disables the legacy coordinate-based drawing route. Closing or moving removes the preview’s tagged rules without rewriting the underlying fill. Finish the trace before saving, since Excel can save an active rule or a temporary visibility change. The separate [Formula Map](README.md#formula-map) adds saved conditional rules to one active sheet. It compares relative formulas to their left and upper neighbors and removes only rules with its own marker.
- **AutoSave** uses a separate local color path. Turn on Accessibility with **Enable local colors** in the Mac app if permitted. The installed helper accepts a same-origin POST at `/cell-preview` with up to 24 ranges described by numeric row and column bounds. AppKit uses Excel’s active Name Box and the visible header bounds to verify the target. The overlay ignores clicks and cannot become the active window. Discontinuous rows or columns use separate rectangles. When more than 24 panels would be needed, the overlay leaves selection to Excel. Its lease expires within 2.35 seconds if the pane stops responding. No workbook formatting is written for this mode. If the Mac cannot verify the position, the worksheet keeps the native selection. The add-in cannot trigger the macOS permission request.
- **New workbooks** may initially expose only sheet tabs. The helper checks the active Excel window and Name Box. On an ordinary, unsplit sheet it can compare Excel’s measured row heights and column widths, zoom, scroll position and viewport with the visible canvas. A frozen or split sheet requires real headers. When the layout is missing, the pane can run the read-only **Check grid** measurement once, request a zero-distance scroll with headings enabled, and check the selection again. Retries use the same window and preview token. If verification fails, Excel’s selection remains visible. The manual check shows only geometry and never sends its diagnostic text to the helper.
- Selecting **Floating window** opens a native Mac panel. It reads the frontmost standard Excel window’s ID and bounds using [Core Graphics window metadata](https://developer.apple.com/documentation/coregraphics/cgwindowlistcopywindowinfo(_:_:)). It reads no screen contents, worksheet names, workbook filenames or window titles from other applications. It positions the new window once with a twelve-point inset, constrained to the visible display. The user can move it freely afterward.
- The Mac window requests focus once, on opening. A worksheet click keeps focus in Excel. AppKit handles a local Escape. For the active trace only, the launcher also registers the single unmodified Escape shortcut with macOS using `RegisterEventHotKey`. It receives a shortcut ID. The Escape shortcut uses no keyboard monitor, event tap, Accessibility permission or simulated input. The binding is system-wide while registered. Only the key trace panel or its own foreground workbook can qualify. It is released on close, app switch, sleep or a failed check.
- In Excel, a readiness request runs roughly every 550 ms while the floating trace is visible and that workbook is foreground. The pane confirms a working Excel selection read using a matching sequence number. A positive reply lasts up to 1.05 seconds. Stale replies cannot renew it. A menu, busy workbook, selection that cannot be read or a conflicting shortcut can interrupt delivery. An edit or app transition just after a successful check can overlap the short lease. Finish editing and use **Control+Option+B** if needed. Activation and focus changes outside the trace never request keyboard focus back from the worksheet.
- For an upgrade, the app’s `--check-startup` mode checks the saved certificate and matching key without binding a port, requesting a dialog, changing trust or accessing Excel. A `vault` result indicates the build cannot currently reuse the key silently. Leave a working session running until the user can unlock Keychain or approve the updated application.
- The compact panel temporarily receives the displayed rows, formula and status via an origin-checked local HTTPS request and a private app pipe. A fresh random 128-bit token binds each view. The HTTP response returns only named actions and numeric indexes. The renderer uses a [nonpersistent WebKit store](https://developer.apple.com/documentation/webkit/wkwebsitedatastore/nonpersistent()) with external resources and network connections disabled. A closed or disconnected session discards its view. A missing heartbeat expires the session after 15 seconds. Other clients fall back to Microsoft’s centered Office dialog or the right pane.
- **Remove setup** unregisters the login item and removes the exact managed certificate and matching key. The app removes its own Excel file only if the file’s identity and SHA-256 both still match. A protected, manually copied, edited or replaced manifest requires review. A failed Keychain cleanup retains its public record for a precise retry.

## Release acceptance on a permitted test Mac

1. Install the candidate on a separate Mac or test account, leaving the previous live installation alone. Check the installer’s current-user destination. Confirm that installation alone has not changed Keychain, Excel or Login Items.
2. Open Formula Trace, select **Open at login**, run setup, and check **Login Items**. Accept only the expected localhost approval if permitted. Use **Check connection**. For a protected Excel folder, check the Finder path without replacing any unrelated file.
3. Set **Floating window**, close the trace, and wait at least six seconds. Open a fresh disposable copy of the synthetic sample. On Summary!B2 press Control+Q as the first command. Confirm the window stays visible for six seconds with the source selected, Down reaches Cash Flow!B4, and Escape restores B2. Repeat in another fresh copy with Control+Shift+Q and expect Cash Flow!B7. Check Right, Up, grouped rows, Escape after a worksheet click, Enter, cross-sheet colors and preformatted cells. In the right pane confirm version 1.0.4 under Keyboard shortcuts. In the [floating window](README.md#floating-window), check the 464 × 250 point content area, the direction picker and both menus. At the minimum height, scroll a long source and target independently. With more than 100 rows and temporary colors active, check both page arrows and verify **Close before saving** stays visible. Confirm a deep single-cell reference still shows the complete address with **Formula tree** on and off.
4. In **Settings → Menu bar icon**, check that **While Excel is open** persists across an app switch and hides the icon when the last Excel process quits. **When Excel is in front** should track focus. Verify **Always** and **Never**, then reopen Formula Trace via Finder. Check the saved setting after quitting and reopening the helper. On a test account, check the login item, one listener per loopback address and silent reuse of the same certificate after signing back in.
5. Remove setup and confirm the login item, exact leaf, private key and unchanged app-created manifest are gone. A Finder-installed manifest should remain. Verify a second removal is harmless.

[TESTING.md](TESTING.md) distinguishes live checks from isolated or outstanding checks.

## Sign and notarize the installer

Build on macOS using an SDK that includes AppKit’s Liquid Glass APIs. Run `npm ci`, `npx playwright install webkit`, `npm test`, `npm run test:stress`, `npm run test:browser`, `npm run package:mac` and `npm run test:pkg -- --browser`. Review the resulting preview checksum and verify it against the artifact you tested.

Use valid Developer ID Application and Developer ID Installer identities for the same team. Set `TEAM_ID` to the team identifier, `TESTED_SHA256` to the approved local package digest and `NOTARY_PROFILE` to an existing [notarytool Keychain profile](https://developer.apple.com/documentation/technotes/tn3147-migrating-to-the-latest-notarization-tool). Keep credentials outside the repository.

```sh
set -eu
version=$(node -p 'require("./package.json").version')
product="Formula-Trace-$version.pkg"
bash packaging/macos/sign.sh "$TEAM_ID" "$TESTED_SHA256"
xcrun notarytool submit "dist/$product" --keychain-profile "$NOTARY_PROFILE" --wait --output-format json > "dist/$product.notary.json"
test "$(plutil -extract status raw "dist/$product.notary.json")" = Accepted
xcrun stapler staple "dist/$product"
(cd dist && shasum -a 256 "$product" > "$product.sha256")
npm run test:pkg -- --release --browser --stress
```

Signing uses the exact tested payload, signs the private runtime and launcher with a secure timestamp and hardened runtime, and grants JIT only to the private runtime. The signed product gets its own welcome screen. If submission is interrupted, check the submission ID or history before retrying. Compute the distribution checksum after stapling. Publish only the verified `.pkg` and its `.sha256` file. Leave the local preview and notarization response out of the release.

### If Apple accepts a package but ticket delivery times out

Submission and ticket delivery use [different Apple services](https://developer.apple.com/documentation/security/customizing-the-notarization-workflow). Keep the signed package and its submission ID. If the previous command was interrupted, run `xcrun stapler validate "dist/$product"` first. A valid ticket means you can continue with the checksum and package tests.

If the package is still unstapled, compare its SHA-256 to the `sha256` in `xcrun notarytool log "$SUBMISSION_ID" --keychain-profile "$NOTARY_PROFILE"`. Confirm that Apple accepted that exact package. Once CloudKit is reachable, resume at `xcrun stapler staple` above. The same accepted package needs no new signing or submission. Leave the working version installed until the signed release passes Gatekeeper and the package checks.
