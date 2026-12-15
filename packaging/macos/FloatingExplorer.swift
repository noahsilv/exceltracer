import AppKit
import WebKit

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
    private let send: (String) -> Void
    private var panel: TracePanel?
    private var web: WKWebView?
    private var owner: CGWindowID?
    private var closing=false
    private var displayed=false
    private var otherApp=false
    private var focusCheck:DispatchWorkItem?
    private var returning=false
    private static var excel:NSRunningApplication? {
        NSRunningApplication.runningApplications(withBundleIdentifier:"com.microsoft.Excel").first
    }

    init(token:String,root:URL,send:@escaping (String)->Void) {
        self.token=token
        self.root=root
        self.send=send
    }

    // The window list exposes bounds and IDs without screen capture.
    // Ignore other owners, titles and content. The frontmost normal Excel
    // window is the workbook that requested this panel.
    private static func workbook() -> (id:CGWindowID, frame:CGRect)? {
        guard let pid=excel?.processIdentifier,
              let top=NSScreen.screens.first?.frame.maxY,
              let windows=CGWindowListCopyWindowInfo([.optionOnScreenOnly,.excludeDesktopElements],kCGNullWindowID) as? [[String:Any]] else { return nil }
        for item in windows {
            guard item[kCGWindowOwnerPID as String] as? pid_t == pid,
                  item[kCGWindowLayer as String] as? Int == 0,
                  let id=item[kCGWindowNumber as String] as? CGWindowID,
                  let bounds=item[kCGWindowBounds as String] as? [String:Any],
                  let rect=CGRect(dictionaryRepresentation:bounds as CFDictionary),
                  rect.width>320, rect.height>180 else { continue }
            return (id,CGRect(x:rect.minX,y:top-rect.maxY,width:rect.width,height:rect.height))
        }
        return nil
    }

    static func initialFrame(workbook:CGRect,screen:CGRect,outerSize:CGSize) -> CGRect {
        let overlap=workbook.intersection(screen)
        let area=overlap.isNull ? screen : overlap
        let width=min(outerSize.width,screen.width,max(480,area.width-24))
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
        let css=try asset("pane.css")+"\n"+asset("window.css")
        let script=try asset("build/dialog.js")
        guard !script.lowercased().contains("</script"), !body.lowercased().contains("<script") else {
            throw CocoaError(.fileReadCorruptFile)
        }
        return """
        <!doctype html><html lang="en"><head><meta charset="utf-8">
        <meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">
        <title>Formula Trace</title><style>\(css)</style></head><body>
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
        prepare(target:target,screen:screen,html:html)
    }

    private func prepare(target:(id:CGWindowID,frame:CGRect),screen:NSScreen,html:String) {
        owner=target.id
        let config=WKWebViewConfiguration()
        config.websiteDataStore = .nonPersistent()
        config.preferences.javaScriptCanOpenWindowsAutomatically=false
        config.userContentController.add(self,name:"formulaTracePanel")
        let content=CGRect(x:0,y:0,width:580,height:195)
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
        window.contentMinSize=NSSize(width:480,height:178)
        window.contentView=view
        window.delegate=self
        window.dismissed={ [weak self] in self?.dismiss() }
        let initial=Self.initialFrame(workbook:target.frame,screen:screen.visibleFrame,outerSize:window.frame.size)
        // Position exactly once. Redraws, worksheet clicks, arrow keys and
        // window resizes must never undo a manual drag.
        window.setFrame(initial,display:false)
        if abs(window.frame.maxX-initial.maxX)<1 && abs(window.frame.maxY-initial.maxY)<1 {
            window.setAccessibilityHelp("Starts at the top right of Excel. Drag the title bar to move the trace.")
        }
        NSWorkspace.shared.notificationCenter.addObserver(self,selector:#selector(activation(_:)),
            name:NSWorkspace.didActivateApplicationNotification,object:nil)
        view.loadHTMLString(html,baseURL:nil)
    }

    // A nonactivating panel can have a focused HTML row while the keyboard
    // still belongs to Excel. Take real AppKit focus for this trace only.
    private func focus() {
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

    // Ask the owning runtime to validate selection and readiness after the
    // native grid has taken focus. A click on the *same* cell does not always
    // generate onSelectionChanged. Coalesce overlapping activation events.
    private func requestGridFocus() {
        focusCheck?.cancel()
        let work=DispatchWorkItem { [weak self] in
            guard let self, !self.closing, !self.otherApp, self.displayed,
                  let panel=self.panel, !panel.isKeyWindow, panel.isVisible,
                  panel.attachedSheet == nil, NSApp.modalWindow == nil,
                  let front=NSWorkspace.shared.frontmostApplication else { return }
            let ourPanel=front.processIdentifier==ProcessInfo.processInfo.processIdentifier &&
                (NSApp.keyWindow == nil || NSApp.keyWindow === panel)
            guard front.bundleIdentifier=="com.microsoft.Excel" || ourPanel else { return }
            self.checkOwner()
            if !self.closing { self.send(#"{"action":"check-selection"}"#) }
        }
        focusCheck=work
        DispatchQueue.main.asyncAfter(deadline:.now()+0.09,execute:work)
    }

    private func hideAndReturn() {
        focusCheck?.cancel()
        focusCheck=nil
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
        let shouldFocus=message.action=="focus"
        guard shouldFocus || message.action=="state", let web,
              let data=shouldFocus ? #"{"kind":"focus"}"# : message.value else { return }
        let first = !displayed
        displayed=true
        if (first || shouldFocus) && !otherApp { focus() }
        guard !closing else { return }
        web.callAsyncJavaScript("window.traceReceive(payload)",arguments:["payload":data],in:nil,in:.page) { [weak self] result in
            if case .failure=result { self?.unavailable() }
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
    func windowDidResignKey(_ notification:Notification) {
        if !closing && !returning { requestGridFocus() }
    }
    private func checkOwner() {
        guard !closing, !otherApp, let owner else { return }
        if Self.workbook()?.id != owner {
            closing=true
            focusCheck?.cancel()
            panel?.orderOut(nil)
            send(#"{"action":"inactive"}"#)
        }
    }
    @objc private func activation(_ event:Notification) {
        guard !closing, let app=event.userInfo?[NSWorkspace.applicationUserInfoKey] as? NSRunningApplication else { return }
        if app.processIdentifier==ProcessInfo.processInfo.processIdentifier { return }
        if app.bundleIdentifier=="com.microsoft.Excel" {
            otherApp=false
            checkOwner()
            if !closing && displayed {
                panel?.orderFront(nil)
                send(#"{"action":"resume-tint"}"#)
                requestGridFocus()
            }
        } else {
            if !otherApp { send(#"{"action":"pause-tint"}"#) }
            otherApp=true
            focusCheck?.cancel()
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
        NSWorkspace.shared.notificationCenter.removeObserver(self)
        hideAndReturn()
        web?.configuration.userContentController.removeScriptMessageHandler(forName:"formulaTracePanel")
        web?.navigationDelegate=nil
        web?.stopLoading()
        panel?.delegate=nil
        panel?.dismissed=nil
        panel?.orderOut(nil)
        panel?.contentView=nil
        panel?.close()
        panel=nil
        web=nil
    }

    #if PANEL_TEST
    static func checkLayout() -> Bool {
        let size=CGSize(width:580,height:227)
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
        let explorer=FloatingExplorer(token:"test",root:path) { messages.append($0) }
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
            print("Embedded panel did not become ready")
            return false
        }
        let model = #"{"revision":1,"rows":[{"cells":["B2","","1.50x","Summary!B2"],"level":1,"expanded":"true","arrow":"▾","active":true,"source":true}],"mode":"inputs","step":"Exploring Summary!B2","status":"Test","formula":[["=<safe>",true]],"tint":"","target":"","tree":false,"backDisabled":true,"list":"Collapse all"}"#
        var passed:Bool?
        view.callAsyncJavaScript("""
            window.traceReceive(payload)
            return document.querySelector('#rows tr[aria-current=true] td:last-child')?.textContent === 'Summary!B2' &&
              document.querySelector('mark')?.textContent === '=<safe>' && !document.querySelector('safe') &&
              typeof Office === 'undefined' && !document.querySelector('script[src]') &&
              document.querySelector('#close').getBoundingClientRect().right <= innerWidth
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
        guard explorer.closing,!window.isVisible,
              messages.filter({$0.contains("escape")}).count==1 else { return false }
        print("Verified isolated WebKit renderer, local Escape and upper-right placement on primary, offset and clipped displays.")
        return true
    }
    #endif
}
