# Formula Trace 0.3.0 for Mac

## Why the helper remains local

[Arixcel Explorer](https://www.arixcel.com/explorer/download) supports desktop Excel on Windows. Its public material describes the installed experience. It does not document the internal implementation in sufficient detail to assume it uses a particular runtime.

Formula Trace already has an Excel task pane, a shared Office runtime, ribbon actions, customizable shortcuts, a trace tree and a click-through tint helper. Microsoft requires an [HTTPS address for the pane](https://learn.microsoft.com/en-us/javascript/api/manifest/sourcelocation). This package serves the add-in from the Mac itself. No Formula Trace hosting account or external server is needed. Excel still loads [Microsoft’s Office.js library](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/referencing-the-javascript-api-for-office-library-from-its-cdn). Internet access to Microsoft may therefore be needed.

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

- The package installs one app for the current user. It has no install scripts. The app uses Apple’s [SMAppService.mainApp](https://developer.apple.com/documentation/servicemanagement/smappservice/mainapp) when you opt into opening at login. macOS controls approval. The app never rewrites Login Items after you turn it off.
- The packaged node process first binds 127.0.0.1 and ::1 on port 3000. It stops if either is occupied. The app never stops another process. A ready indication requires a TLS check of the local HTML, JavaScript and shortcuts on both addresses. **Check connection** also loads the exact packaged HTML with macOS’s standard TLS verification.
- Only explicit setup or renewal can request trust. The self-signed certificate is a non-CA TLS leaf for DNS localhost with a one-year lifetime, scoped to SSL and localhost in the user’s login Keychain. The private key is stored as a nonsynchronizing login Keychain item under the certificate fingerprint. During startup it travels over an anonymous pipe to the bundled runtime. The key never appears in a URL, process arguments, environment variables, log or project file.
- The public certificate and setup records live in `~/Library/Application Support/Formula Trace/Direct/`. The portable launcher’s older session certificate and receipt have separate names and lifetimes. An ordinary start checks the saved leaf, its dates, trust and the matching private key. The launcher suppresses interactive prompts during its own quiet login Keychain read. If these checks fail, it stops and displays a warning through the menu bar. **Authorize saved key** performs a single interactive read for this certificate and leaves the existing trust, Login Items and Excel registration unchanged. An update with a different ad hoc signature may require approval. The app never silently renews a certificate or retries in a loop.
- Setup looks for the standard Finder and add-in ID filenames in [Excel’s wef folder](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac). It keeps existing copies. Login reads the last setup result without accessing the Excel container. The setup status cannot prove that a particular workbook activated the add-in.
- The helper serves allowlisted pane files and two same-origin POST endpoints. The highlight request contains only rectangle geometry, colors and a short-lived random session ID. The tint helper starts on demand and stops after five quiet seconds. It draws click-through rectangles and does not edit cell styles. The separate Formula Map is saved if you save a mapped workbook.
- Selecting **Floating window** opens a native Mac panel. It reads the frontmost standard Excel window’s ID and bounds using [Core Graphics window metadata](https://developer.apple.com/documentation/coregraphics/cgwindowlistcopywindowinfo(_:_:)). It reads no screen contents, worksheet names, workbook filenames or window titles from other applications. It positions the new window once with a twelve-point inset, constrained to the visible display. The user can move it freely afterward.
- The Mac window requests focus once, on opening. A worksheet click keeps focus in Excel. AppKit handles a local Escape. For the active trace only, the launcher also registers the single unmodified Escape shortcut with macOS using `RegisterEventHotKey`. It receives a shortcut ID. It uses no keyboard monitor, event tap, Accessibility permission or simulated input. The binding is system-wide while registered. Only the key trace panel or its own foreground workbook can qualify. It is released on close, app switch, sleep or a failed check.
- In Excel, a readiness request runs roughly every 550 ms while the floating trace is visible and that workbook is foreground. The pane confirms a working Excel selection read using a matching sequence number. A positive reply lasts up to 1.05 seconds. Stale replies cannot renew it. A menu, busy workbook, selection that cannot be read or a conflicting shortcut can interrupt delivery. An edit or app transition just after a successful check can overlap the short lease. Finish editing and use **Control+Option+B** if needed. Activation and focus changes outside the trace never request keyboard focus back from the worksheet.
- For an upgrade, the app’s `--check-startup` mode checks the saved certificate and matching key without binding a port, requesting a dialog, changing trust or accessing Excel. A `vault` result indicates the build cannot currently reuse the key silently. Leave a working session running until the user can unlock Keychain or approve the updated application.
- The compact panel temporarily receives the displayed rows, formula and status via an origin-checked local HTTPS request and a private app pipe. A fresh random 128-bit token binds each view. The HTTP response returns only named actions and numeric indexes. The renderer uses a [nonpersistent WebKit store](https://developer.apple.com/documentation/webkit/wkwebsitedatastore/nonpersistent()) with external resources and network connections disabled. A closed or disconnected session discards its view. A missing heartbeat expires the session after 15 seconds. Other clients fall back to Microsoft’s centered Office dialog or the right pane.
- **Remove setup** unregisters the login item and removes the exact managed certificate and matching key. The app removes its own Excel file only if the file’s identity and SHA-256 both still match. A protected, manually copied, edited or replaced manifest requires review. A failed Keychain cleanup retains its public record for a precise retry.

## Release acceptance on a permitted test Mac

1. Install the candidate on a separate Mac or test account, leaving the previous live installation alone. Check the installer’s current-user destination. Confirm that installation alone has not changed Keychain, Excel or Login Items.
2. Open Formula Trace, select **Open at login**, run setup, and check **Login Items**. Accept only the expected localhost approval if permitted. Use **Check connection**. For a protected Excel folder, check the Finder path without replacing any unrelated file.
3. Select the add-in in desktop Excel and test both directions on a disposable copy of the synthetic sample. Check Right, Up, grouped rows, Escape after a worksheet click, Enter, cross-sheet tinting and preformatted cells. Confirm version 0.3.0 in the pane.
4. Quit and reopen the app, then sign out and back in when convenient. Check for a single menu-bar item, one listener on each loopback address, the same certificate fingerprint and no new prompt. Verify that turning off automatic startup persists across a sign-in.
5. Remove setup and confirm the login item, exact leaf, private key and unchanged app-created manifest are gone. A Finder-installed manifest should remain. Verify a second removal is harmless.

[TESTING.md](TESTING.md) distinguishes the live checks from isolated or outstanding checks. The preview is unsigned and has no Apple notarization. A production release needs a stable Developer ID identity and notarization.
