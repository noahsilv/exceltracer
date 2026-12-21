import AppKit
import WebKit
import Carbon.HIToolbox

// Register one named shortcut, never a keyboard monitor. A registration
// lives only while the trace can use it. The app gets an ID, not key data.
private final class TraceEscape {
    private static let signature: OSType = 0x46544553 // FTES
    @MainActor private static var serial: UInt32 = 0
    private var handler: EventHandlerRef?
    private var shortcut: EventHotKeyRef?
    private var current: UInt32 = 0
    var pressed: (() -> Void)?
    var armed: Bool {
        #if PANEL_TEST
        if simulated { return true }
        #endif
        return shortcut != nil
    }

    private static let receive: EventHandlerUPP = { _,event,context in
        guard let event, let context else { return OSStatus(eventNotHandledErr) }
        var identifier=EventHotKeyID()
        let result=GetEventParameter(event,EventParamName(kEventParamDirectObject),
            EventParamType(typeEventHotKeyID),nil,MemoryLayout<EventHotKeyID>.size,nil,&identifier)
        guard result == noErr else { return OSStatus(eventNotHandledErr) }
        let instance=Unmanaged<TraceEscape>.fromOpaque(context).takeUnretainedValue()
        return instance.accept(identifier) ? noErr : OSStatus(eventNotHandledErr)
    }

    private func accept(_ id:EventHotKeyID) -> Bool {
        guard armed, id.signature == Self.signature, id.id == current else { return false }
        pressed?()
        return true
    }

    @MainActor @discardableResult func arm() -> Bool {
        precondition(Thread.isMainThread)
        if armed { return true }
        if handler == nil {
            var kind=EventTypeSpec(eventClass:OSType(kEventClassKeyboard),eventKind:UInt32(kEventHotKeyPressed))
            guard InstallEventHandler(GetApplicationEventTarget(),Self.receive,1,&kind,
                Unmanaged.passUnretained(self).toOpaque(),&handler)==noErr else { return false }
        }
        Self.serial &+= 1
        current=Self.serial
        let id=EventHotKeyID(signature:Self.signature,id:current)
        return RegisterEventHotKey(UInt32(kVK_Escape),0,id,GetApplicationEventTarget(),
            UInt32(kEventHotKeyNoOptions),&shortcut)==noErr && armed
    }

    func release() {
        if let shortcut {
            self.shortcut=nil
            UnregisterEventHotKey(shortcut)
        }
    }

    func stop() {
        release()
        pressed=nil
        if let handler {
            RemoveEventHandler(handler)
            self.handler=nil
        }
    }

    deinit { stop() }

    #if PANEL_TEST
    // Exercise stale/foreign event handling using synthetic identifiers
    // only. Do not reserve Escape or post a system input event in CI.
    private var simulated=false
    static func checkIDs() -> Bool {
        let item=TraceEscape()
        let id=EventHotKeyID(signature:signature,id:19)
        var count=0
        item.pressed={count+=1}
        item.current=id.id
        guard !item.accept(id) else { return false }
        item.simulated=true
        guard !item.accept(EventHotKeyID(signature:signature,id:18)),
              !item.accept(EventHotKeyID(signature:0,id:19)),item.accept(id),count==1 else {return false}
        item.simulated=false
        return !item.accept(id) && count==1
    }
    #endif
}

// An ordinary, movable window owned by Formula Trace. Displaying a trace
// never repositions Excel's windows or asks for Accessibility permissions.
private final class TracePanel: NSPanel {
    override var canBecomeKey: Bool { true }
    override var canBecomeMain: Bool { false }
    var dismissed: (() -> Void)?
    // Intercept only unmodified Escape delivered to this window. WKWebView
    // and its toolbar can otherwise claim it before cancelOperation runs.
    // Never monitor the keyboard in Excel or in other applications.
    override func sendEvent(_ event: NSEvent) {
        if (event.type == .keyDown || event.type == .keyUp), event.keyCode == 53,
           event.modifierFlags.intersection([.command,.option,.control,.shift]).isEmpty,
           (firstResponder as? NSTextInputClient)?.hasMarkedText() != true {
            dismissed?()
            return
        }
        super.sendEvent(event)
    }
    override func cancelOperation(_ sender: Any?) { dismissed?() }
}

final class FloatingExplorer: NSObject, WKScriptMessageHandler, WKNavigationDelegate, NSWindowDelegate {
    let token: String
    private let root: URL
    private let workspace: NotificationCenter
    private let send: (String) -> Void
    private let clearShading: () -> Void
    private var panel: TracePanel?
    private var web: WKWebView?
    private var controls: TraceToolbar?
    private var owner: CGWindowID?
    private var closing=false
    private var displayed=false
    private var otherApp=false
    private var returning=false
    var showsTrace:Bool { displayed && !closing && !returning && !otherApp && panel?.isVisible==true }
    private static var excel:NSRunningApplication? {
        NSRunningApplication.runningApplications(withBundleIdentifier:"com.microsoft.Excel").first
    }

    init(token:String,root:URL,workspace:NotificationCenter = NSWorkspace.shared.notificationCenter,
         clearShading:@escaping ()->Void = {},send:@escaping (String)->Void) {
        self.token=token
        self.root=root
        self.workspace=workspace
        self.clearShading=clearShading
        self.send=send
    }

    // The window list exposes bounds and IDs without screen capture.
    // Ignore other owners, titles and content. The frontmost normal Excel
    // window is the workbook that requested this panel.
    private static func workbook() -> (id:CGWindowID, frame:CGRect, blocked:Bool)? {
        guard let pid=excel?.processIdentifier,
              let top=NSScreen.screens.first?.frame.maxY,
              let windows=CGWindowListCopyWindowInfo([.optionOnScreenOnly,.excludeDesktopElements],kCGNullWindowID) as? [[String:Any]] else { return nil }
        var blocked=false
        for item in windows {
            guard item[kCGWindowOwnerPID as String] as? pid_t == pid,
                  let layer=item[kCGWindowLayer as String] as? Int,
                  let id=item[kCGWindowNumber as String] as? CGWindowID,
                  let bounds=item[kCGWindowBounds as String] as? [String:Any],
                  let rect=CGRect(dictionaryRepresentation:bounds as CFDictionary) else { continue }
            if layer==0 && rect.width>320 && rect.height>180 {
                return (id,CGRect(x:rect.minX,y:top-rect.maxY,width:rect.width,height:rect.height),blocked)
            }
            // A menu, sheet or small Excel dialog can sit above the workbook.
            if (layer>=NSWindow.Level.popUpMenu.rawValue && rect.width>24 && rect.height>20) ||
                (layer==0 && rect.width>100 && rect.height>60) { blocked=true }
        }
        return nil
    }

    static func initialFrame(workbook:CGRect,screen:CGRect,outerSize:CGSize) -> CGRect {
        let overlap=workbook.intersection(screen)
        let area=overlap.isNull ? screen : overlap
        let width=min(outerSize.width,screen.width,max(464,area.width-24))
        let height=min(outerSize.height,screen.height,max(190,area.height-24))
        let x=max(screen.minX,min(area.maxX-12-width,screen.maxX-width))
        let y=max(screen.minY,min(area.maxY-12-height,screen.maxY-height))
        return CGRect(x:x,y:y,width:width,height:height)
    }

    // Reuse the same renderer without loading Microsoft Office.js, a remote
    // document or the workbook. Inline only app resources. Sheet values
    // arrive separately as structured WebKit arguments and render as text.
    static func document(_ root:URL) throws -> String {
        func asset(_ name:String) throws -> String {
            try String(contentsOf:root.appendingPathComponent("public/"+name),encoding:.utf8)
        }
        let source=try asset("window.html")
        guard let start=source.range(of:"<body>"),let end=source.range(of:"</body>"),
              start.upperBound<end.lowerBound else { throw CocoaError(.fileReadCorruptFile) }
        let body=source[start.upperBound..<end.lowerBound]
        let css=try asset("mac-window.css")
        let script=try asset("build/dialog.js")
        guard !script.lowercased().contains("</script"), !body.lowercased().contains("<script") else {
            throw CocoaError(.fileReadCorruptFile)
        }
        return """
        <!doctype html><html lang="en"><head><meta charset="utf-8">
        <meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">
        <title>Formula Trace</title><style>\(css)</style></head><body data-mac-toolbar>
        \(body)
        <script type="module">\(script)</script></body></html>
        """
    }

    func open() {
        guard let target=Self.workbook(),
              let screen=NSScreen.screens.max(by:{ a,b in
                  let one=a.frame.intersection(target.frame), two=b.frame.intersection(target.frame)
                  return one.width*one.height < two.width*two.height
              }), let html=try? Self.document(root) else { unavailable();return }
        prepare(target:(target.id,target.frame),screen:screen,html:html)
    }

    private func prepare(target:(id:CGWindowID,frame:CGRect),screen:NSScreen,html:String) {
        owner=target.id
        let config=WKWebViewConfiguration()
        config.websiteDataStore = .nonPersistent()
        config.preferences.javaScriptCanOpenWindowsAutomatically=false
        config.userContentController.add(self,name:"formulaTracePanel")
        let content=CGRect(x:0,y:0,width:464,height:250)
        let view=WKWebView(frame:content,configuration:config)
        view.navigationDelegate=self
        view.allowsBackForwardNavigationGestures=false
        let window=TracePanel(contentRect:content,styleMask:[.titled,.resizable,.closable],
                              backing:.buffered,defer:false)
        panel=window
        web=view
        window.title="Formula Trace"
        window.isReleasedWhenClosed=false
        window.hidesOnDeactivate=false
        window.isRestorable=false
        window.isFloatingPanel=true
        window.level=NSWindow.Level(rawValue:NSWindow.Level.floating.rawValue+1)
        window.becomesKeyOnlyIfNeeded=false
        window.collectionBehavior=[.transient,.fullScreenAuxiliary,.moveToActiveSpace]
        window.contentMinSize=NSSize(width:464,height:160)
        let bar=TraceToolbar { [weak self] action in self?.toolbarAction(action) }
        controls=bar
        bar.install(on:window)
        window.setContentSize(content.size)
        TraceToolbar.place(view,in:window)
        window.delegate=self
        window.dismissed={ [weak self] in self?.dismiss() }
        let initial=Self.initialFrame(workbook:target.frame,screen:screen.visibleFrame,outerSize:window.frame.size)
        // Position exactly once. Redraws, worksheet clicks, arrow keys and
        // window resizes must never undo a manual drag.
        window.setFrame(initial,display:false)
        bar.fit(in:window)
        if abs(window.frame.maxX-initial.maxX)<1 && abs(window.frame.maxY-initial.maxY)<1 {
            window.setAccessibilityHelp("Starts at the top right of Excel. Drag the title bar to move the trace.")
        }
        workspace.addObserver(self,selector:#selector(activation(_:)),
            name:NSWorkspace.didActivateApplicationNotification,object:nil)
        escapeShortcut.pressed={ [weak self] in self?.onEscape() }
        for event in [NSWorkspace.sessionDidResignActiveNotification, NSWorkspace.willSleepNotification,
                      NSWorkspace.screensDidSleepNotification] {
            workspace.addObserver(self,selector:#selector(suspendShortcut(_:)),name:event,object:nil)
        }
        for event in [NSWorkspace.sessionDidBecomeActiveNotification, NSWorkspace.didWakeNotification,
                      NSWorkspace.screensDidWakeNotification] {
            workspace.addObserver(self,selector:#selector(resumeShortcut(_:)),name:event,object:nil)
        }
        view.loadHTMLString(html,baseURL:nil)
    }

    // Return focus only after an explicit toolbar click in our own key
    // window. Never take the keyboard from a user working in Excel.
    private func toolbarAction(_ action:TraceToolbar.Command) {
        guard !closing, !returning, let panel, let web else { return }
        if action == .escape { dismiss();return }
        if action != .window { send("{\"action\":\"\(action.rawValue)\"}") }
        if action != .sidebar && panel.isKeyWindow && NSApp.keyWindow === panel {
            panel.makeFirstResponder(web)
        }
    }

    // A nonactivating panel can have a focused HTML row while the keyboard
    // still belongs to Excel. Take real AppKit focus for this trace only.
    private func focusOnOpen() {
        guard !closing, !otherApp, let panel, let web else { return }
        checkOwner()
        guard !closing else { return }
        let front=NSWorkspace.shared.frontmostApplication
        let inExcel=front?.bundleIdentifier=="com.microsoft.Excel"
        let inTrace=front?.processIdentifier==ProcessInfo.processInfo.processIdentifier
        if inExcel || inTrace {
            guard NSApp.modalWindow == nil, panel.attachedSheet == nil,
                  !inTrace || NSApp.keyWindow == nil || NSApp.keyWindow === panel else { return }
            // AppKit can retain a stale keyWindow pointer after the panel
            // resigned. Reorder that one panel once. Reusing the stale
            // pointer alone makes makeKey() a no-op.
            if inTrace && NSApp.keyWindow === panel && !panel.isKeyWindow { panel.orderOut(nil) }
            panel.makeKeyAndOrderFront(nil)
            // Cooperative activation alone can leave Excel as the key app
            // after a user invokes the shortcut. Request the handoff only
            // from that same frontmost Excel window, never over another app.
            if inExcel || !panel.isKeyWindow { NSApp.activate(ignoringOtherApps:true) }
            panel.makeKey()
        } else if !panel.isVisible {
            // No activation request if the user switched applications while
            // the Office runtime was opening. Wait for Excel to return.
            otherApp=true
            send(#"{"action":"pause-tint"}"#)
            return
        } else { return }
        panel.makeFirstResponder(web)
    }

    private let escapeShortcut=TraceEscape()
    private var shortcutCheck:DispatchWorkItem?
    private var probeSerial:UInt32=0
    private var outstandingProbe:UInt32?
    private var probeSentAt:TimeInterval=0
    private var gridValidUntil:TimeInterval=0
    private var gridExpiry:DispatchWorkItem?
    private var reportedUnavailable=false
    private var suspended=false

    enum Destination { case panel, grid, nowhere }

    // Keep the decision separate from event delivery. Recheck the front app
    // and workbook on each press, even if a notification is still queued.
    static func destination(visible:Bool, sameWorkbook:Bool, blocked:Bool,
                            traceInFront:Bool, excelInFront:Bool) -> Destination {
        guard visible, sameWorkbook, !blocked else { return .nowhere }
        if traceInFront { return .panel }
        return excelInFront ? .grid : .nowhere
    }

    private func destination() -> Destination {
        guard !closing, !returning, !suspended, !otherApp, displayed,
              let panel, panel.isVisible, !panel.isMiniaturized, let owner,
              let front=NSWorkspace.shared.frontmostApplication else { return .nowhere }
        let own=front.processIdentifier==ProcessInfo.processInfo.processIdentifier
        let excel=front.bundleIdentifier=="com.microsoft.Excel"
        guard own || excel, let target=Self.workbook() else { return .nowhere }
        let blocked=panel.attachedSheet != nil || NSApp.modalWindow != nil ||
            (own && (!panel.isKeyWindow || NSApp.keyWindow !== panel ||
                     (panel.firstResponder as? NSTextInputClient)?.hasMarkedText()==true)) ||
            (excel && target.blocked)
        return Self.destination(visible:true,sameWorkbook:target.id==owner,blocked:blocked,
                                traceInFront:own,excelInFront:excel)
    }

    private func clearLease() {
        gridExpiry?.cancel()
        gridExpiry=nil
        gridValidUntil=0
    }

    private func clearShortcut() {
        shortcutCheck?.cancel()
        shortcutCheck=nil
        outstandingProbe=nil
        clearLease()
        escapeShortcut.release()
    }

    private func armShortcut() {
        if !escapeShortcut.arm() && !reportedUnavailable {
            reportedUnavailable=true
            send(#"{"action":"shortcut-unavailable"}"#)
        }
    }

    // No event tap, Accessibility permission, global keyboard monitor or
    // synthetic keystrokes. This one shortcut is released on app/workbook
    // changes, sleep, busy Excel, expiry, a closed panel or a lost connection.
    static func eligible(_ target:Destination, at time:TimeInterval, validUntil:TimeInterval) -> Bool {
        target == .panel || (target == .grid && validUntil>time)
    }

    private func onEscape() {
        let target=destination()
        let now=ProcessInfo.processInfo.systemUptime
        guard Self.eligible(target,at:now,validUntil:gridValidUntil) else {
            clearShortcut()
            return
        }
        dismiss()
    }

    private func scheduleCheck(after delay:Double) {
        shortcutCheck?.cancel()
        guard !closing, !returning, displayed, !suspended, !otherApp else { return }
        let check=DispatchWorkItem { [weak self] in self?.refreshShortcut() }
        shortcutCheck=check
        DispatchQueue.main.asyncAfter(deadline:.now()+delay,execute:check)
    }

    // No focus requests here. Excel owns the mouse and keyboard after a
    // worksheet click. A short lease prevents a stalled or editing workbook
    // keeping the shortcut. Only one selection read can be outstanding.
    private func refreshShortcut() {
        shortcutCheck?.cancel()
        shortcutCheck=nil
        switch destination() {
        case .panel:
            outstandingProbe=nil
            clearLease()
            armShortcut()
        case .grid:
            let now=ProcessInfo.processInfo.systemUptime
            if now>=gridValidUntil { escapeShortcut.release() }
            if outstandingProbe == nil || now-probeSentAt>1.0 {
                probeSerial &+= 1
                outstandingProbe=probeSerial
                probeSentAt=now
                send("{\"action\":\"check-selection\",\"probe\":\(probeSerial)}")
            }
            scheduleCheck(after:0.55)
        case .nowhere:
            clearShortcut()
            if !closing, !otherApp, !suspended, panel?.isVisible==true,
                NSWorkspace.shared.frontmostApplication?.bundleIdentifier=="com.microsoft.Excel" {
                checkOwner()
                scheduleCheck(after:0.65)
            }
        }
    }

    private func acceptGridCheck(_ message:HelperMessage) {
        guard let text=message.value, let id=UInt32(text), let pending=outstandingProbe, id==pending else { return }
        outstandingProbe=nil
        let now=ProcessInfo.processInfo.systemUptime
        guard destination() == .grid, now-probeSentAt<1.0 else { return }
        clearLease()
        if message.action=="grid-ready" {
            // Expiry must unregister the shortcut even between probes. A
            // canceled callback from a previous lease cannot affect a new one.
            let deadline=now+1.05
            gridValidUntil=deadline
            let expiry=DispatchWorkItem { [weak self] in
                guard let self, self.gridValidUntil==deadline else { return }
                self.clearLease()
                self.escapeShortcut.release()
            }
            gridExpiry=expiry
            DispatchQueue.main.asyncAfter(deadline:.now()+1.05,execute:expiry)
            armShortcut()
        } else {
            escapeShortcut.release()
        }
    }

    @objc private func suspendShortcut(_ note:Notification) {
        suspended=true
        clearShortcut()
    }

    @objc private func resumeShortcut(_ note:Notification) {
        suspended=false
        scheduleCheck(after:0.2)
    }

    func windowDidResize(_ note:Notification) {
        if let panel, !closing { controls?.fit(in:panel) }
    }

    func windowDidBecomeKey(_ note:Notification) {
        if !closing && !returning { refreshShortcut() }
    }

    func windowDidResignKey(_ note:Notification) {
        clearShortcut()
        scheduleCheck(after:0.035)
    }

    private func hideAndReturn() {
        clearShortcut()
        // Excel can be busy when Escape arrives. Remove visible rectangles
        // now, without waiting for the worksheet round trip.
        if !returning { clearShading() }
        let restore = !returning && !otherApp && displayed && NSApp.isActive &&
            (NSApp.keyWindow===panel || NSApp.keyWindow == nil) && NSApp.modalWindow == nil &&
            NSWorkspace.shared.frontmostApplication?.processIdentifier==ProcessInfo.processInfo.processIdentifier &&
            owner != nil && Self.workbook()?.id==owner
        returning=true
        panel?.orderOut(nil)
        if restore, let excel=Self.excel {
            NSApp.yieldActivation(to:excel)
            _ = excel.activate(options:[])
        }
    }

    func receive(_ message:HelperMessage) {
        if closing { return }
        if message.action=="check" { checkOwner();return }
        if message.action=="grid-ready" || message.action=="grid-busy" {
            acceptGridCheck(message)
            return
        }
        guard message.action=="state", let web, let data=message.value else { return }
        if !displayed {
            displayed=true
            if !otherApp { focusOnOpen();refreshShortcut() }
        }
        guard !closing else { return }
        web.callAsyncJavaScript("return window.traceReceive(payload)",arguments:["payload":data],in:nil,in:.page) { [weak self] result in
            guard let self, !self.closing else { return }
            switch result {
            case .success(let value):
                if let flags=value as? [String:Any] { self.controls?.update(flags) }
            case .failure: self.unavailable()
            }
        }
    }

    func userContentController(_ controller:WKUserContentController,didReceive message:WKScriptMessage) {
        guard !closing, message.frameInfo.isMainFrame, message.webView===web,
              let text=message.body as? String, text.utf8.count<=300 else { return }
        // A click on Close and a native Escape take the same idempotent
        // path. Hide immediately, even while Excel is finishing a sync.
        if let data=text.data(using:.utf8),
           let action=(try? JSONSerialization.jsonObject(with:data) as? [String:Any])?["action"] as? String,
           action=="escape" || action=="enter" {
            dismiss(restore:action=="escape")
        } else { send(text) }
    }
    func webViewWebContentProcessDidTerminate(_ webView:WKWebView) { unavailable() }
    func webView(_ webView:WKWebView,didFail navigation:WKNavigation!,withError error:Error) { unavailable() }
    func webView(_ webView:WKWebView,didFailProvisionalNavigation navigation:WKNavigation!,withError error:Error) { unavailable() }
    func windowShouldClose(_ sender:NSWindow) -> Bool { dismiss();return false }
    private func checkOwner() {
        guard !closing, !otherApp, let owner else { return }
        if Self.workbook()?.id != owner {
            closing=true
            clearShortcut()
            clearShading()
            panel?.orderOut(nil)
            send(#"{"action":"inactive"}"#)
        }
    }
    @objc private func activation(_ event:Notification) {
        guard !closing, let app=event.userInfo?[NSWorkspace.applicationUserInfoKey] as? NSRunningApplication else { return }
        if app.processIdentifier==ProcessInfo.processInfo.processIdentifier {
            if !otherApp { refreshShortcut() }
        } else if app.bundleIdentifier=="com.microsoft.Excel" {
            let returningToExcel=otherApp
            otherApp=false
            checkOwner()
            if !closing && displayed {
                if returningToExcel {
                    panel?.orderFront(nil)
                    send(#"{"action":"resume-tint"}"#)
                }
                // Never call activate, makeKey or makeFirstResponder after a grid click.
                scheduleCheck(after:0.03)
            }
        } else {
            if !otherApp { send(#"{"action":"pause-tint"}"#) }
            otherApp=true
            clearShortcut()
            clearShading()
            panel?.orderOut(nil)
        }
    }
    private func unavailable() {
        if !closing { send(#"{"action":"unavailable"}"#) }
        close()
    }
    private func dismiss(restore:Bool = true) {
        if closing { return }
        closing=true
        hideAndReturn()
        send(restore ? #"{"action":"escape"}"# : #"{"action":"enter"}"#)
    }
    func close() {
        closing=true
        workspace.removeObserver(self)
        escapeShortcut.stop()
        hideAndReturn()
        web?.configuration.userContentController.removeScriptMessageHandler(forName:"formulaTracePanel")
        web?.navigationDelegate=nil
        web?.stopLoading()
        panel?.delegate=nil
        panel?.dismissed=nil
        panel?.toolbar?.delegate=nil
        panel?.toolbar=nil
        controls=nil
        panel?.orderOut(nil)
        panel?.contentView=nil
        panel?.close()
        panel=nil
        web=nil
    }

    #if PANEL_TEST
    static func checkLayout() -> Bool {
        guard TraceEscape.checkIDs(),
              eligible(.panel,at:10,validUntil:0),
              eligible(.grid,at:9.99,validUntil:10),
              !eligible(.grid,at:10,validUntil:10),
              !eligible(.grid,at:10.01,validUntil:10),
              !eligible(.nowhere,at:9,validUntil:10),
              destination(visible:true,sameWorkbook:true,blocked:false,traceInFront:true,excelInFront:false) == .panel,
              destination(visible:true,sameWorkbook:true,blocked:false,traceInFront:false,excelInFront:true) == .grid,
              destination(visible:false,sameWorkbook:true,blocked:false,traceInFront:true,excelInFront:false) == .nowhere,
              destination(visible:true,sameWorkbook:false,blocked:false,traceInFront:false,excelInFront:true) == .nowhere,
              destination(visible:true,sameWorkbook:true,blocked:true,traceInFront:false,excelInFront:true) == .nowhere,
              destination(visible:true,sameWorkbook:true,blocked:false,traceInFront:false,excelInFront:false) == .nowhere else { return false }
        let size=CGSize(width:464,height:302)
        let screens=[CGRect(x:0,y:60,width:1512,height:890),CGRect(x:-1440,y:-300,width:1440,height:870)]
        for screen in screens {
            let excel=screen.insetBy(dx:80,dy:70)
            let actual=initialFrame(workbook:excel,screen:screen,outerSize:size)
            guard excel.contains(actual),actual.size==size,actual.maxX==excel.maxX-12,actual.maxY==excel.maxY-12,
                  screen.contains(initialFrame(workbook:excel.offsetBy(dx:400,dy:400),screen:screen,outerSize:size)),
                  screen.contains(initialFrame(workbook:excel.offsetBy(dx:-1100,dy:-500),screen:screen,outerSize:size)) else { return false }
        }
        let path=URL(fileURLWithPath:FileManager.default.currentDirectoryPath)
        guard let content=try? document(path), !content.contains("https://"), !content.contains("<script src"),
              content.contains("default-src 'none'"),content.contains("formulaTracePanel") else { return false }
        // Exercise the real embedded WKWebView and its CSP without opening
        // a window, looking up Excel, reading a Keychain or connecting online.
        guard let display=NSScreen.screens.first else { return false }
        var messages=[String]()
        var clears=0
        // Test panels have a synthetic owner. Real app switches during the
        // run must not issue pause-tint or inactive before WebKit's ready.
        let explorer=FloatingExplorer(token:"test",root:path,workspace:NotificationCenter(),
                                      clearShading:{ clears+=1 }) { messages.append($0) }
        explorer.prepare(target:(id:1,frame:display.visibleFrame),screen:display,html:content)
        defer { explorer.close() }
        func until(_ finished:()->Bool) -> Bool {
            let end=Date().addingTimeInterval(12)
            while !finished() && Date() < end { RunLoop.main.run(until:Date().addingTimeInterval(0.03)) }
            return finished()
        }
        guard until({ !messages.isEmpty }),messages.first?.contains("ready")==true,
              let window=explorer.panel,let view=explorer.web,!window.isVisible,
              !view.configuration.websiteDataStore.isPersistent else {
            print("Embedded panel did not become ready. First test message:",messages.first ?? "none")
            return false
        }
        guard let controls=explorer.controls,controls.checkControls(in:window),
              messages.dropFirst().compactMap({ text -> String? in
                  (try? JSONSerialization.jsonObject(with:Data(text.utf8)) as? [String:String])?["action"]
              })==["dependents","inputs","back","highlight","tree","sidebar"] else {
            print("Native toolbar failed its offscreen command check")
            return false
        }
        print("Toolbar commands passed, frame",window.frame.size,"view",view.frame.size)
        #if compiler(>=6.2)
        if #available(macOS 26.0, *),
           !NSWorkspace.shared.accessibilityDisplayShouldReduceTransparency,
           !NSWorkspace.shared.accessibilityDisplayShouldIncreaseContrast {
            guard let root=window.contentView,let glass=root.subviews.first as? NSGlassEffectView,
                  glass.style == .regular, window.titlebarAppearsTransparent, !window.isOpaque else { return false }
            let original=window.frame
            for size in [window.minSize,NSSize(width:720,height:320),original.size] {
                window.setFrame(NSRect(origin:original.origin,size:size),display:false)
                root.layoutSubtreeIfNeeded()
                guard controls.fits(in:window), !glass.hasAmbiguousLayout, !view.hasAmbiguousLayout,
                      abs(view.frame.height-window.contentLayoutRect.height)<1,
                      abs(glass.frame.minY-view.frame.maxY)<1, glass.frame.height>0,
                      abs(glass.frame.width-view.frame.width)<1, view.frame.height>=160,
                      abs(glass.frame.maxY-root.bounds.maxY)<1 else { return false }
            }
            print("Regular Liquid Glass verified over the title bar only at minimum, enlarged and default sizes.")
        } else if window.contentView !== view { return false }
        #endif
        let model = #"{"revision":1,"rows":[{"cells":["B2","","1.50x","Summary!B2"],"level":1,"expanded":"true","arrow":"▾","active":true,"source":true}],"mode":"inputs","source":"Summary!B2","step":"Exploring Summary!B2","status":"Test","formula":[["=<safe>",true]],"tint":"","target":"","tree":false,"backDisabled":true,"list":"Collapse all"}"#
        var passed:Bool?
        view.callAsyncJavaScript("""
            // AppKit may assign the WebView its first tab stop before
            // the Excel model arrives. A splitter must never take it.
            const initial=document.querySelector('[tabindex="0"]')
            if (!initial?.matches('table[role=treegrid]')) return false
            const flags=window.traceReceive(payload)
            if (document.activeElement?.matches('.divider')) return false
            const compact=flags?.dependents===false && flags.back===false &&
              document.querySelector('#rows tr[aria-current=true] td:nth-child(4)')?.textContent === 'Summary!B2' &&
              document.querySelector('#rows tr[aria-current=true] td:nth-child(3)')?.textContent === '1.50x' &&
              document.querySelector('#step')?.textContent === 'Summary!B2' &&
              !document.querySelector('nav').offsetHeight && document.querySelector('#keep').offsetHeight>0 &&
              document.querySelector('footer').getBoundingClientRect().bottom<=innerHeight &&
              document.querySelector('mark')?.textContent === '=<safe>' && !document.querySelector('safe') &&
              typeof Office === 'undefined' && !document.querySelector('script[src]') &&
              document.querySelector('#close').getBoundingClientRect().right <= innerWidth
            if (!compact) return false
            const field=document.getElementById('formula'), shortHeight=field.clientHeight
            const long=JSON.parse(payload)
            // Reuse an expanded row in the actual AppKit WebView. A
            // terminal cell has neither a symbol nor an expansion state.
            const mixed=JSON.parse(payload)
            mixed.revision++
            mixed.rows=['0.50','12.50%','(12.00)','1,250.25'].map((number,i)=>({
              cells:['C'+(i+1),'',number,'Summary!C'+(i+1)],level:2,
              expanded:i===1?'false':null,arrow:i===1?'▸':'',active:i===0,source:false
            }))
            window.traceReceive(JSON.stringify(mixed))
            const bounds=el=>{
              const text=document.createRange()
              text.selectNodeContents(el)
              return text.getBoundingClientRect()
            }
            const edge=bounds(document.querySelector('thead th:nth-child(3)').firstChild).right
            for(const [i,r] of [...document.querySelectorAll('#rows tr')].entries()) {
              if (r.querySelector('.twisty').textContent!==(i===1?'▸':'') ||
                  r.hasAttribute('aria-expanded')!==(i===1)) return false
              const label=r.cells[0].querySelector('.reference > :last-child')
              if (!label || label.textContent!=='C'+(i+1) || label.scrollWidth>label.clientWidth) return false
              const address=bounds(label), value=bounds(r.cells[2])
              if (Math.abs(value.right-edge)>.5 || Math.abs(address.top-value.top)>.5) return false
            }
            const sheet="Forecast cash flow (North East)"
            const refs=Array.from({length:198},(_,i)=>"'"+sheet+"'!$A$"+(i+1))
            const last=refs.pop()
            long.formula=[['=SUM(N("'+'x'.repeat(171)+'"),'+refs.join(',')+',',false],[last,true],[')',false]]
            long.target='=198+'+Array(6).fill('N("'+'y'.repeat(220)+'")').join('+')
            long.rows=Array.from({length:100},(_,i)=>({
              cells:['A'+(i+99),'',String(i+99),sheet+'!A'+(i+99)],level:2,
              expanded:null,arrow:'',active:i===99,source:false,group:false,marked:false
            }))
            long.revision=mixed.revision+1
            long.previous=true
            window.traceReceive(JSON.stringify(long))
            if (document.querySelector('#rows tr[aria-expanded],#rows .twisty:not(:empty)')) return false
            const target=document.getElementById('target-formula'), list=document.getElementById('scroll')
            const mark=field.querySelector('mark').getClientRects()[0]
            const row=list.querySelector('tr[aria-current=true]').getBoundingClientRect()
            const area=field.getBoundingClientRect(), table=list.getBoundingClientRect()
            if (field.textContent.length!==8192 || field.clientHeight<=shortHeight ||
                field.scrollTop<=0 || mark.top<area.top-1 || mark.bottom>area.bottom+1 ||
                target.scrollHeight<=target.clientHeight || list.scrollTop<=0 ||
                row.top<table.top+list.querySelector('thead').offsetHeight-1 || row.bottom>table.bottom+1 ||
                document.querySelector('footer').getBoundingClientRect().bottom>innerHeight+1 ||
                document.documentElement.scrollWidth>innerWidth+1) return false
            field.scrollTop=50
            target.scrollTop=65
            long.tint='Color paused'
            window.traceReceive(JSON.stringify(long))
            return field.scrollTop===50 && target.scrollTop===65
            """,arguments:["payload":model],in:nil,in:.page) { result in
                switch result {
                case .success(let output): passed=output as? Bool ?? false
                case .failure: passed=false
                }
            }
        guard until({passed != nil}),passed==true,!window.isVisible else {
            print("Embedded panel renderer failed");return false
        }
        // Deliver events directly to our own offscreen window. This is a
        // local dispatch test, with no global key tap or system event posting.
        func escape(_ type:NSEvent.EventType) -> NSEvent? {
            NSEvent.keyEvent(with:type,location:.zero,modifierFlags:[],timestamp:0,
                windowNumber:window.windowNumber,context:nil,characters:"\u{1b}",
                charactersIgnoringModifiers:"\u{1b}",isARepeat:false,keyCode:53)
        }
        guard !window.styleMask.contains(.nonactivatingPanel),
              let down=escape(.keyDown),let up=escape(.keyUp) else { return false }
        window.sendEvent(down)
        window.sendEvent(up)
        window.cancelOperation(nil)
        guard explorer.closing,!window.isVisible,clears==1,
              messages.filter({$0.contains("escape")}).count==1 else { return false }
        print("Verified embedded WebKit with 8,192 characters, separate scroll regions, scoped Escape, local Escape and upper-right placement.")
        return true
    }
    #endif
}
