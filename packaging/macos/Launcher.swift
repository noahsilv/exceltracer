import AppKit

private let resources = Bundle.main.resourceURL!
private let helpers = Bundle.main.bundleURL.appendingPathComponent("Contents/Helpers")
private let catalog = "~/Library/Containers/com.microsoft.Excel/Data/Documents/wef"

private final class Launcher: NSObject, NSApplicationDelegate {
    private var panel: NSWindow!
    private var service: Process?
    private var command: Pipe?
    private var quitting = false
    private var stopping = false
    private let state = NSTextField(labelWithString: "Ready to start")
    private let message = NSTextField(wrappingLabelWithString: "")
    private let start = NSButton(title: "Start Formula Trace", target: nil, action: #selector(toggle))
    private let skip = NSButton(checkboxWithTitle: "Already installed in Excel? Start the server only.", target: nil, action: nil)
    private let sample = NSButton(title: "Open sample in Excel", target: nil, action: #selector(openSample))
    private let readyText = "Select Home → Add-ins → Formula Trace in Excel. Try Control+Q for precedents or Control+Shift+Q for dependents. Keep this app open while tracing."

    private func label(_ text: String, size: CGFloat = 13, bold: Bool = false) -> NSTextField {
        let field = NSTextField(wrappingLabelWithString: text)
        field.font = .systemFont(ofSize: size, weight: bold ? .semibold : .regular)
        field.preferredMaxLayoutWidth = 482
        return field
    }

    func applicationDidFinishLaunching(_ notification: Notification) {
        let menu = NSMenu()
        let appMenu = NSMenu()
        let item = menu.addItem(withTitle: "Formula Trace", action: nil, keyEquivalent: "")
        menu.setSubmenu(appMenu, for: item)
        appMenu.addItem(withTitle: "Hide Formula Trace", action: #selector(NSApplication.hide(_:)), keyEquivalent: "h")
        appMenu.addItem(withTitle: "Quit Formula Trace", action: #selector(NSApplication.terminate(_:)), keyEquivalent: "q")
        NSApp.mainMenu = menu
        panel = NSWindow(contentRect: NSRect(x: 0, y: 0, width: 540, height: 466),
                         styleMask: [.titled, .closable, .miniaturizable], backing: .buffered, defer: false)
        panel.title = "Formula Trace"
        panel.isReleasedWhenClosed = false
        let stack = NSStackView()
        stack.orientation = .vertical
        stack.alignment = .leading
        stack.spacing = 12
        stack.translatesAutoresizingMaskIntoConstraints = false
        let view = panel.contentView!
        view.addSubview(stack)
        NSLayoutConstraint.activate([
            stack.topAnchor.constraint(equalTo: view.topAnchor, constant: 24),
            stack.leadingAnchor.constraint(equalTo: view.leadingAnchor, constant: 29),
            stack.trailingAnchor.constraint(equalTo: view.trailingAnchor, constant: -29)
        ])
        let icon = NSImageView(image: NSApp.applicationIconImage)
        icon.widthAnchor.constraint(equalToConstant: 52).isActive = true
        icon.heightAnchor.constraint(equalToConstant: 52).isActive = true
        stack.addArrangedSubview(NSStackView(views: [icon,label("Formula Trace for Excel", size: 23, bold: true)]))
        state.font = .systemFont(ofSize: 16, weight: .semibold)
        stack.addArrangedSubview(state)
        message.preferredMaxLayoutWidth = 482
        message.widthAnchor.constraint(equalToConstant: 482).isActive = true
        message.heightAnchor.constraint(greaterThanOrEqualToConstant: 63).isActive = true
        message.stringValue = "Start runs a private HTTPS server on localhost:3000. Approve the Formula Trace localhost certificate only if your Mac allows it. Stop or quit to remove this session’s certificate."
        stack.addArrangedSubview(message)
        stack.addArrangedSubview(skip)
        start.target = self
        start.keyEquivalent = "\r"
        sample.target = self
        sample.isEnabled = false
        stack.addArrangedSubview(NSStackView(views: [start, sample]))
        let rule = NSBox()
        rule.boxType = .separator
        rule.widthAnchor.constraint(equalToConstant: 482).isActive = true
        stack.addArrangedSubview(rule)
        stack.addArrangedSubview(label("If Excel’s add-in folder is protected", bold: true))
        stack.addArrangedSubview(label("Copy the folder path. In Finder press ⇧⌘G, paste it and press Return. Use Show manifest to copy manifest.xml into that folder. Keep one Formula Trace copy. Save your work before restarting Excel."))
        let show = NSButton(title: "Show manifest", target: self, action: #selector(showManifest))
        let copy = NSButton(title: "Copy Excel folder path", target: self, action: #selector(copyFolder))
        stack.addArrangedSubview(NSStackView(views: [show,copy]))
        panel.center()
        panel.makeKeyAndOrderFront(nil)
        NSApp.activate(ignoringOtherApps: true)
    }

    @objc private func showManifest() {
        NSWorkspace.shared.activateFileViewerSelecting([resources.appendingPathComponent("manifest.xml")])
    }

    @objc private func copyFolder(_ sender: NSButton) {
        NSPasteboard.general.clearContents()
        NSPasteboard.general.setString(catalog, forType: .string)
        sender.title = "Folder path copied"
        DispatchQueue.main.asyncAfter(deadline: .now()+2) { sender.title = "Copy Excel folder path" }
    }

    @objc private func openSample() {
        guard let excel = NSWorkspace.shared.urlForApplication(withBundleIdentifier: "com.microsoft.Excel") else {
            message.stringValue = "Microsoft Excel for Mac was not found. Install desktop Excel to open the sample."
            return
        }
        do {
            let dir = FileManager.default.temporaryDirectory.appendingPathComponent("Formula Trace "+UUID().uuidString)
            let book = dir.appendingPathComponent("Debt-Model-Mac.xlsx")
            try FileManager.default.createDirectory(at: dir, withIntermediateDirectories: false)
            try FileManager.default.copyItem(at: resources.appendingPathComponent("examples/Debt-Model-Mac.xlsx"), to: book)
            NSWorkspace.shared.open([book], withApplicationAt: excel, configuration: .init()) { _, error in
                if error != nil { DispatchQueue.main.async { self.message.stringValue = "Excel could not open a sample copy." } }
            }
        } catch { message.stringValue = "Could not create a temporary copy of the sample." }
    }

    @objc private func toggle() {
        guard service == nil else { stop(); return }
        let child = Process(), output = Pipe(), input = Pipe()
        child.executableURL = helpers.appendingPathComponent("node")
        child.currentDirectoryURL = resources
        child.arguments = [resources.appendingPathComponent("scripts/mac-app.mjs").path] +
            (skip.state == .on ? ["--serve-only"] : [])
        child.environment = ["HOME": NSHomeDirectory(), "PATH": "/usr/bin:/bin:/usr/sbin:/sbin",
                             "TMPDIR": NSTemporaryDirectory(), "LANG": "en_US.UTF-8"]
        child.standardOutput = output
        child.standardInput = input
        child.standardError = FileHandle.nullDevice
        service = child
        command = input
        stopping = false
        start.title = "Stop"
        start.keyEquivalent = ""
        skip.isEnabled = false
        state.stringValue = "Starting…"
        message.stringValue = "Check for a macOS Keychain prompt for Formula Trace localhost. Approve only if permitted."
        child.terminationHandler = { task in
            DispatchQueue.main.async { self.ended(task, status: task.terminationStatus) }
        }
        do { try child.run() }
        catch { ended(child, status: 1); return }
        DispatchQueue.global().async {
            let reader = output.fileHandleForReading
            var data = Data()
            while true {
                let chunk = reader.availableData
                if chunk.isEmpty { break }
                data.append(chunk)
                while let end = data.firstIndex(of: 10) {
                    let line = String(decoding: data[..<end], as: UTF8.self)
                    data.removeSubrange(...end)
                    if line.hasPrefix("READY ") {
                        DispatchQueue.main.async { self.started(child, mode: String(line.dropFirst(6))) }
                    }
                }
            }
        }
    }

    private func started(_ child: Process, mode: String) {
        guard service === child && !stopping else { return }
        state.stringValue = "Running on this Mac"
        sample.isEnabled = true
        switch mode {
        case "manual":
            message.stringValue = "The server is ready. If Formula Trace is missing from Excel, use the Finder steps below. If it is already installed, select Home → Add-ins → Formula Trace."
        case "review":
            message.stringValue = "Check Excel’s folder for an older or duplicate Formula Trace manifest. Keep one current copy. Leave other add-ins in place."
        case "installed":
            message.stringValue = "Manifest installed. Save your work and restart Excel if it is open. Select Home → Add-ins → Formula Trace, then try Control+Q in Summary!B2 in the sample."
        default: message.stringValue = readyText
        }
    }

    private func stop() {
        guard !stopping else { return }
        stopping = true
        state.stringValue = "Stopping…"
        message.stringValue = "Waiting for the server and certificate cleanup to finish."
        start.isEnabled = false
        sample.isEnabled = false
        try? command?.fileHandleForWriting.close()
    }

    private func ended(_ child: Process, status: Int32) {
        guard service === child else { return }
        command = nil
        service = nil
        start.title = "Start Formula Trace"
        start.isEnabled = true
        start.keyEquivalent = "\r"
        sample.isEnabled = false
        skip.isEnabled = true
        let clean = stopping && status == 0
        state.stringValue = clean ? "Stopped" : "Needs attention"
        if clean { message.stringValue = "The server has stopped and its certificate was cleaned up." }
        else if status == 3 { message.stringValue = "Port 3000 is in use. A previous launcher may already be running. Stop it there before starting this one." }
        else if status == 2 { message.stringValue = "The server stopped. Certificate cleanup failed. Retry when Keychain access is available, or contact your administrator." }
        else { message.stringValue = "The server could not run. Check Keychain approval, local permissions and your organization’s policy. Retry only if permitted." }
        if quitting {
            if !clean && status != 3 {
                let alert = NSAlert()
                alert.messageText = state.stringValue
                alert.informativeText = message.stringValue
                alert.runModal()
            }
            NSApp.reply(toApplicationShouldTerminate: true)
        }
    }

    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool { true }
    func applicationShouldTerminate(_ sender: NSApplication) -> NSApplication.TerminateReply {
        if service == nil { return .terminateNow }
        quitting = true
        stop()
        return .terminateLater
    }
}

let app = NSApplication.shared
private let delegate = Launcher()
app.delegate = delegate
app.setActivationPolicy(.regular)
app.run()
