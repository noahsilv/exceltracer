import AppKit
import ServiceManagement

private let resources = Bundle.main.resourceURL!
private let catalog = "~/Library/Containers/com.microsoft.Excel/Data/Documents/wef"
private let receipt = NSHomeDirectory() + "/Library/Application Support/Formula Trace/Direct/localhost.cer"
private let hasReceipt = { FileManager.default.fileExists(atPath:receipt) }

// A fresh app can have no Background Task Management record. macOS 27
// reports .notFound until the first explicit registration succeeds.
private func mayRegister(_ status:SMAppService.Status) -> Bool {
    status == .notRegistered || status == .notFound
}

private final class Launcher: NSObject, NSApplicationDelegate {
    private var panel: NSWindow!
    private var statusItem: NSStatusItem!
    private var helper: LocalHelper?
    private var explorer: FloatingExplorer?
    private var ready = false
    private var working = false
    private var quitting = false
    private var next: String?
    private var result: HelperMessage?
    private var removeLoginFailed = false
    private var requestedLogin = false
    private var needsKeyAccess = false
    private let state = NSTextField(labelWithString:"Set up Formula Trace")
    private let message = NSTextField(wrappingLabelWithString:"")
    private let certificate = NSTextField(labelWithString:"")
    private let loginState = NSTextField(wrappingLabelWithString:"")
    private let login = NSButton(checkboxWithTitle:"Open at login",target:nil,action:#selector(changeLogin))
    private let primary = NSButton(title:"Set up for Excel",target:nil,action:#selector(mainAction))
    private let maintenance = NSButton(title:"Renew certificate…",target:nil,action:#selector(renew))
    private let remove = NSButton(title:"Remove setup…",target:nil,action:#selector(removeSetup))
    private let connection = NSButton(title:"Check connection",target:nil,action:#selector(checkConnection))
    private let rowWidth: CGFloat = 518

    private func label(_ text: String, size: CGFloat = 13, bold: Bool = false) -> NSTextField {
        let field = NSTextField(wrappingLabelWithString:text)
        field.font = .systemFont(ofSize:size,weight:bold ? .semibold : .regular)
        field.preferredMaxLayoutWidth = rowWidth
        return field
    }

    private func buildPanel() {
        panel = NSWindow(contentRect:NSRect(x:0,y:0,width:576,height:510),
            styleMask:[.titled,.closable,.miniaturizable],backing:.buffered,defer:false)
        panel.title = "Formula Trace"
        panel.isReleasedWhenClosed = false
        let stack = NSStackView()
        stack.orientation = .vertical
        stack.alignment = .leading
        stack.spacing = 11
        stack.translatesAutoresizingMaskIntoConstraints = false
        let view = panel.contentView!
        view.addSubview(stack)
        NSLayoutConstraint.activate([
            stack.topAnchor.constraint(equalTo:view.topAnchor,constant:24),
            stack.leadingAnchor.constraint(equalTo:view.leadingAnchor,constant:29),
            stack.widthAnchor.constraint(equalToConstant:rowWidth)
        ])
        func rule() {
            let rule = NSBox()
            rule.boxType = .separator
            rule.widthAnchor.constraint(equalToConstant:rowWidth).isActive = true
            stack.addArrangedSubview(rule)
        }
        func paragraph(_ field: NSTextField, height: CGFloat) {
            field.preferredMaxLayoutWidth = rowWidth
            field.widthAnchor.constraint(equalToConstant:rowWidth).isActive = true
            field.heightAnchor.constraint(greaterThanOrEqualToConstant:height).isActive = true
            stack.addArrangedSubview(field)
        }
        let icon = NSImageView(image:NSApp.applicationIconImage)
        icon.widthAnchor.constraint(equalToConstant:50).isActive = true
        icon.heightAnchor.constraint(equalToConstant:50).isActive = true
        stack.addArrangedSubview(NSStackView(views:[icon,label("Formula Trace for Excel",size:22,bold:true)]))
        state.font = .systemFont(ofSize:16,weight:.semibold)
        stack.addArrangedSubview(state)
        paragraph(message,height:65)
        for button in [login,primary,connection,maintenance,remove] { button.target = self }
        primary.keyEquivalent = "\r"
        stack.addArrangedSubview(NSStackView(views:[primary,connection]))
        rule()
        let settings = NSButton(title:"Login Items…",target:self,action:#selector(openSettings))
        stack.addArrangedSubview(NSStackView(views:[login,settings]))
        loginState.textColor = .secondaryLabelColor
        paragraph(loginState,height:34)
        certificate.font = .systemFont(ofSize:12)
        certificate.textColor = .secondaryLabelColor
        stack.addArrangedSubview(certificate)
        stack.addArrangedSubview(NSStackView(views:[maintenance,remove]))
        rule()
        stack.addArrangedSubview(label("If Excel cannot find Formula Trace",bold:true))
        stack.addArrangedSubview(label("If Formula Trace is missing, copy its manifest and press ⌘V in the wef folder. Leave other add-ins in place. Save your work before restarting Excel."))
        let show = NSButton(title:"Show manifest",target:self,action:#selector(showManifest))
        let folder = NSButton(title:"Copy manifest and open folder",target:self,action:#selector(copyAndShow))
        let copy = NSButton(title:"Copy folder path",target:self,action:#selector(copyFolder))
        stack.addArrangedSubview(NSStackView(views:[folder,show,copy]))
        panel.setContentSize(NSSize(width:576,height:max(510,stack.fittingSize.height+52)))
        panel.center()
    }

    #if PANEL_TEST
    func validatePanel() -> Bool {
        guard mayRegister(.notRegistered), mayRegister(.notFound), !mayRegister(.enabled), !mayRegister(.requiresApproval) else { return false }
        guard FloatingExplorer.checkLayout() else { return false }
        buildPanel()
        state.stringValue = "Helper ready · check the manifest"
        message.stringValue = "The helper serves Excel on this Mac at https://localhost:3000. Setup adds a one-year, localhost-only certificate to your login Keychain and tries to add Formula Trace to Excel. Approve only if permitted."
        certificate.stringValue = "HTTPS · localhost only · Expires 2027-12-14 (UTC)"
        loginState.stringValue = "Automatic startup needs attention. Check Login Items in System Settings. You can also open Formula Trace from your Applications folder."
        primary.title = "Open sample in Excel"
        guard let view = panel.contentView, let stack = view.subviews.first as? NSStackView else { return false }
        view.layoutSubtreeIfNeeded()
        print("Setup panel", Int(view.bounds.width), "×", Int(view.bounds.height), "with",stack.arrangedSubviews.count,"rows")
        guard !panel.isVisible, view.bounds.contains(stack.frame) else { return false }
        for row in stack.arrangedSubviews {
            // AppKit text fields draw a 2 pt bezel outside their alignment rect.
            let rect = row.alignmentRect(forFrame:row.frame)
            if rect.maxX > rowWidth + 1 || rect.minX < -1 { return false }
            if let group = row as? NSStackView, group.views.contains(where:{ $0 is NSButton && $0.frame.width < $0.fittingSize.width - 1 }) { return false }
        }
        return true
    }
    #endif

    func applicationDidFinishLaunching(_ notification: Notification) {
        statusItem = NSStatusBar.system.statusItem(withLength:NSStatusItem.variableLength)
        statusItem.button?.image = NSImage(systemSymbolName:"function",accessibilityDescription:"Formula Trace")
        let menu = NSMenu()
        let show = menu.addItem(withTitle:"Formula Trace…",action:#selector(showWindow),keyEquivalent:"")
        show.target = self
        menu.addItem(.separator())
        menu.addItem(withTitle:"Quit Formula Trace",action:#selector(NSApplication.terminate(_:)),keyEquivalent:"q")
        statusItem.menu = menu
        buildPanel()
        refreshLogin(initial:true)
        if hasReceipt() {
            begin("start")
        } else {
            setupText()
            showWindow()
        }
    }

    func applicationShouldHandleReopen(_ sender:NSApplication,hasVisibleWindows flag:Bool) -> Bool {
        showWindow()
        return true
    }

    @objc private func showWindow() {
        if hasReceipt() { refreshLogin() }
        panel.makeKeyAndOrderFront(nil)
        NSApp.activate(ignoringOtherApps:true)
    }

    private func setupText() {
        update("Set up once for this account",
            "The helper serves Excel on this Mac at https://localhost:3000. Setup adds a one-year, localhost-only certificate to your login Keychain and tries to add Formula Trace to Excel. Approve only if permitted.")
        certificate.stringValue = "The private key stays in your Mac’s Keychain between sessions."
    }

    private func update(_ title:String,_ details:String) {
        state.stringValue = title
        message.stringValue = details
        statusItem.button?.toolTip = "Formula Trace · "+title
        primary.title = ready ? "Open sample in Excel" : (needsKeyAccess ? "Authorize saved key…" : (hasReceipt() ? "Retry setup" : "Set up for Excel"))
        primary.isEnabled = !working
        connection.isEnabled = ready && !working
        login.isEnabled = !working
        maintenance.isEnabled = hasReceipt() && !working
        remove.isEnabled = !working && (hasReceipt() ||
            FileManager.default.fileExists(atPath:(receipt as NSString).deletingLastPathComponent) ||
            SMAppService.mainApp.status == .enabled || SMAppService.mainApp.status == .requiresApproval)
    }

    private func refreshLogin(initial:Bool = false, failed:Bool = false) {
        let status = SMAppService.mainApp.status
        login.state = status == .enabled || (initial && !hasReceipt() && mayRegister(status)) ? .on : .off
        if failed || status == .requiresApproval {
            loginState.stringValue = "Automatic startup needs attention. Check Login Items in System Settings. You can also open Formula Trace from your Applications folder."
        } else if status == .enabled {
            loginState.stringValue = "Formula Trace starts quietly when you sign in. Close this window to keep it available in Excel. Use the ƒ menu to quit."
        } else if !hasReceipt() {
            loginState.stringValue = "With this option selected, the helper starts in the menu bar when you sign in. You can change this later."
        } else {
            loginState.stringValue = "Automatic startup is off. Open Formula Trace from your Applications folder once per session. Closing this window keeps it running."
        }
    }

    private func setLogin(_ enabled:Bool) {
        let service = SMAppService.mainApp
        do {
            if enabled && mayRegister(service.status) { try service.register() }
            if !enabled && [.enabled,.requiresApproval].contains(service.status) { try service.unregister() }
            refreshLogin(failed:enabled != (service.status == .enabled))
        } catch {
            refreshLogin(failed:true)
            loginState.stringValue = "Login item change failed (macOS "+String((error as NSError).code)+"). If permitted, add Formula Trace from your Applications folder in Login Items."
        }
    }

    @objc private func changeLogin() {
        if hasReceipt() { setLogin(login.state == .on) }
    }
    @objc private func openSettings() { SMAppService.openSystemSettingsLoginItems() }
    @objc private func showManifest() {
        NSWorkspace.shared.activateFileViewerSelecting([resources.appendingPathComponent("manifest.xml")])
    }
    @objc private func copyAndShow() {
        let file = resources.appendingPathComponent("manifest.xml")
        NSPasteboard.general.clearContents()
        guard NSPasteboard.general.writeObjects([file as NSURL]) else {
            message.stringValue = "Use Show manifest to copy manifest.xml in Finder."
            return
        }
        message.stringValue = "In Finder, press ⌘V only if Formula Trace is missing. If Finder asks to replace an existing file, cancel and check the add-in ID first."
        let destination = URL(fileURLWithPath:(catalog as NSString).expandingTildeInPath,isDirectory:true)
        NSWorkspace.shared.open(destination,configuration:.init()) { _, error in
            if error != nil {
                DispatchQueue.main.async {
                    self.message.stringValue = "Open the wef folder in Finder with Copy folder path and ⇧⌘G. If permitted, create wef under Excel’s Documents folder. Then choose Show manifest."
                }
            }
        }
    }
    @objc private func copyFolder(_ sender:NSButton) {
        NSPasteboard.general.clearContents()
        NSPasteboard.general.setString(catalog,forType:.string)
        sender.title = "Path copied"
        DispatchQueue.main.asyncAfter(deadline:.now()+2) { sender.title = "Copy folder path" }
    }

    @objc private func mainAction() {
        if ready { openSample(); return }
        if needsKeyAccess { begin("authorize"); return }
        requestedLogin = login.state == .on
        begin("setup")
    }

    private func openSample() {
        guard let excel = NSWorkspace.shared.urlForApplication(withBundleIdentifier:"com.microsoft.Excel") else {
            message.stringValue = "Install Microsoft Excel for Mac to open the sample."
            return
        }
        do {
            let dir = FileManager.default.temporaryDirectory.appendingPathComponent("Formula Trace "+UUID().uuidString)
            let book = dir.appendingPathComponent("Formula Trace Sample "+String(UUID().uuidString.prefix(6))+".xlsx")
            try FileManager.default.createDirectory(at:dir,withIntermediateDirectories:false)
            try FileManager.default.copyItem(at:resources.appendingPathComponent("examples/Debt-Model-Mac.xlsx"),to:book)
            NSWorkspace.shared.open([book],withApplicationAt:excel,configuration:.init()) { _, error in
                if error != nil { DispatchQueue.main.async { self.message.stringValue = "Excel could not open a sample copy." } }
            }
        } catch { message.stringValue = "Could not create a temporary copy of the sample." }
    }

    @objc private func checkConnection() {
        guard let current = helper, ready else { return }
        connection.isEnabled = false
        let cfg = URLSessionConfiguration.ephemeral
        cfg.timeoutIntervalForRequest = 5
        cfg.connectionProxyDictionary = [:]
        let session = URLSession(configuration:cfg)
        let url = URL(string:"https://localhost:3000/index.html")!
        session.dataTask(with:url) { data, response, _ in
            let expected = try? Data(contentsOf:resources.appendingPathComponent("public/index.html"))
            let ok = (response as? HTTPURLResponse)?.statusCode == 200 && response?.url == url && data != nil && data == expected
            DispatchQueue.main.async {
                guard self.helper === current && self.ready else { return }
                self.connection.isEnabled = true
                self.message.stringValue = ok
                    ? "macOS accepted the certificate and loaded this copy of the pane. In Excel, choose Home → Add-ins → Formula Trace. Try Control+Q for precedents or Control+Shift+Q for dependents."
                    : "macOS could not load the local pane. Quit Formula Trace and reopen it to check the certificate and the local connection."
            }
        }.resume()
        session.finishTasksAndInvalidate()
    }

    private func confirm(_ title:String,_ text:String,_ button:String) -> Bool {
        let alert = NSAlert()
        alert.messageText = title
        alert.informativeText = text
        alert.addButton(withTitle:"Cancel")
        alert.addButton(withTitle:button)
        return alert.runModal() == .alertSecondButtonReturn
    }

    @objc private func renew() {
        guard confirm("Replace this account’s certificate?",
            "Renewal stops the helper and removes its old localhost certificate and key first. Approve the replacement only if permitted. If you cancel approval, run setup again to reconnect.", "Renew") else { return }
        requestedLogin = false
        restart("renew")
    }

    @objc private func removeSetup() {
        guard confirm("Remove Formula Trace setup?",
            "This stops the helper, removes its login item, certificate and private key, and removes the unchanged manifest created by this setup. Older or manually copied manifests stay in Excel. Your workbooks stay open.", "Remove setup") else { return }
        setLogin(false)
        removeLoginFailed = [.enabled,.requiresApproval].contains(SMAppService.mainApp.status)
        restart("remove")
    }

    private func restart(_ mode:String) {
        if let helper {
            next = mode
            working = true
            ready = false
            update("Stopping the local helper…","Waiting for active connections to close.")
            helper.stop()
        } else { begin(mode) }
    }

    private func begin(_ mode:String) {
        guard helper == nil else { return }
        if mode != "authorize" { needsKeyAccess = false }
        let child = LocalHelper(mode)
        helper = child
        ready = false
        working = true
        result = nil
        certificate.stringValue = "HTTPS · localhost only"
        if mode == "remove" {
            update("Removing setup…","Removing this account’s Formula Trace certificate, key and registration.")
        } else if mode == "authorize" {
            update("Checking the saved key…","If you trust this build, choose Always Allow only for “Formula Trace for Excel localhost key” to reuse this key on future starts. Allow grants access once.")
        } else if mode == "start" {
            update("Checking the local connection…","Checking the saved certificate and testing the pane on this Mac.")
        } else {
            update("Setting up Formula Trace…","If macOS requests approval, check that the certificate is Formula Trace for Excel localhost. Approve only if permitted.")
        }
        DispatchQueue.global(qos:.utility).async {
            let ok = child.run { event in
                DispatchQueue.main.async { self.receive(event,child) }
            }
            DispatchQueue.main.async { self.ended(child,ok) }
        }
    }

    private func receive(_ event:HelperMessage,_ child:LocalHelper) {
        guard helper === child else { return }
        if event.event == "panel" {
            guard ready && !quitting, let token=event.token, token.utf8.count==32 else { return }
            if event.action == "open" {
                explorer?.close()
                if panel.attachedSheet == nil { panel.orderOut(nil) }
                explorer=FloatingExplorer(token:token,root:resources) { [weak child] value in child?.panelAction(token,value) }
                explorer?.open()
            } else if let current=explorer, current.token==token {
                if event.action == "close" { current.close(); explorer=nil }
                else { current.receive(event) }
            }
            return
        }
        result = event
        guard event.event == "ready" else { return }
        if quitting { child.stop(); return }
        ready = true
        needsKeyAccess = false
        statusItem.button?.image = NSImage(systemSymbolName:"function",accessibilityDescription:"Formula Trace")
        working = false
        if child.mode == "setup" && requestedLogin { setLogin(true) } else { refreshLogin() }
        certificate.stringValue = "HTTPS · localhost only · Expires "+(event.expires ?? "soon")+" (UTC)"
        switch event.status {
        case "manual":
            update("Helper ready · check Excel","In Excel, press Control+Q. Under Open traces in, choose Right pane or Floating window. If Formula Trace is missing, Excel’s folder is protected. Use the Finder buttons below to copy the manifest.")
        case "review":
            update("Helper ready · check the manifest","Check Excel’s wef folder for an older or duplicate Formula Trace manifest. Keep one current copy. Leave other add-ins in place.")
        default:
            update("Local helper ready","In Excel, press Control+Q for precedents or Control+Shift+Q for dependents. Under Open traces in, choose Right pane or Floating window. On first setup, save your work and restart Excel if the add-in is missing.")
        }
    }

    private func ended(_ child:LocalHelper,_ ok:Bool) {
        guard helper === child else { return }
        explorer?.close()
        explorer=nil
        helper = nil
        working = false
        ready = false
        if quitting { NSApp.reply(toApplicationShouldTerminate:true); return }
        if let command = next {
            next = nil
            begin(command)
            return
        }
        if ok && result?.event == "removed" {
            refreshLogin()
            certificate.stringValue = "Managed certificate and key removed."
            var text = "Quit Formula Trace and move the app to the Trash."
            if result?.status == "kept" { text += " Check Excel’s wef folder in Finder for a manual or edited Formula Trace manifest." }
            if removeLoginFailed { text += " Remove Formula Trace in Login Items before deleting the app." }
            update(removeLoginFailed ? "Check Login Items" : "Setup removed",text)
            return
        }
        let text: String
        switch result?.status {
        case "EADDRINUSE": text = "Port 3000 is busy. Quit any earlier Formula Trace launcher before retrying. No other service was stopped."
        case "vault":
            needsKeyAccess = hasReceipt()
            text = needsKeyAccess
                ? "Unlock your login Keychain if needed. After an update, authorize only “Formula Trace for Excel localhost key”. Always Allow lets this build reuse that key. Allow works once. Renew only if the key is missing."
                : "Could not save the local key. Unlock your login Keychain and retry setup if permitted."
        case "expired","untrusted": text = "The saved certificate has expired or is no longer trusted. Renew only if your Mac and organization permit it."
        case "clock": text = "The certificate is not valid yet. Check the date and time on this Mac."
        case "trust": text = "Certificate approval was declined or unavailable. Retry setup only if permitted."
        case "receipt": text = "The saved certificate record could not be verified. No unmatched certificate will be removed. Contact support."
        case "cleanup": text = "Removal was incomplete. Your certificate record was kept. Check Keychain access and retry Remove setup."
        case "health": text = "The helper could not verify the pane, its JavaScript and shortcuts. Check the installed app and retry."
        default: text = "The helper stopped or could not start. Check local permissions and your organization’s policy, then retry."
        }
        update(needsKeyAccess ? "Saved key needs your approval" : "Needs attention",text)
        if child.mode != "start" { showWindow() }
        else { statusItem.button?.image = NSImage(systemSymbolName:"exclamationmark.triangle",accessibilityDescription:"Formula Trace needs attention") }
    }

    func applicationShouldTerminateAfterLastWindowClosed(_ sender:NSApplication) -> Bool { false }
    func applicationShouldTerminate(_ sender:NSApplication) -> NSApplication.TerminateReply {
        guard let helper else { return .terminateNow }
        quitting = true
        if ready || next != nil { helper.stop() }
        return .terminateLater
    }
}

@main
private struct FormulaTrace {
    static func main() {
        signal(SIGPIPE,SIG_IGN)
        if let flag=CommandLine.arguments.dropFirst().first, flag=="--diagnose" || flag=="--check-startup" {
            let quiet=flag=="--check-startup"
            var passed = false
            let ok = LocalHelper(quiet ? "preflight" : "diagnose").run { event in
                passed = event.event == "checked" && event.status == "passed"
                if event.event == "error" { print("Check failed", event.status ?? "unknown") }
            }
            guard ok && passed else { exit(1) }
            print(quiet ? "Formula Trace can reuse the saved localhost identity without prompting." :
                "Formula Trace passed isolated setup, HTTPS, restart and removal checks.")
            return
        }
        let app = NSApplication.shared
        let delegate = Launcher()
        #if PANEL_TEST
        exit(delegate.validatePanel() ? 0 : 1)
        #else
        app.delegate = delegate
        app.setActivationPolicy(.accessory)
        withExtendedLifetime(delegate) { app.run() }
        #endif
    }
}
