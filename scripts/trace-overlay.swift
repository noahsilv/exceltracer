// Click-through shading in Excel's top-left screen coordinates.
// The packaged app draws in its existing process. Only the portable launcher
// uses the standalone entry point at the end of this file.
import AppKit

struct TintFrame: Decodable {
    let until: Double
    let areas: [[Int]]
    var valid: Bool {
        until.isFinite && areas.count <= 24 && areas.allSatisfy { area in
            area.count == 5 && (-65536...65536).contains(area[0]) &&
            (-65536...65536).contains(area[1]) && (1...8192).contains(area[2]) &&
            (1...8192).contains(area[3]) && (0...2).contains(area[4])
        }
    }
}

private final class TintPanel: NSPanel {
    override var canBecomeKey: Bool { false }
    override var canBecomeMain: Bool { false }
}

private final class Tint: NSView {
    var kind=0
    var local=false
    override func draw(_ dirtyRect: NSRect) {
        if local {
            let color=kind==1 ? NSColor.systemPink : (kind==2 ? .systemGreen : .systemBlue)
            color.withAlphaComponent(0.28).setFill()
            bounds.fill()
            color.withAlphaComponent(0.94).setStroke()
            let path=NSBezierPath(rect:bounds.insetBy(dx:1,dy:1))
            path.lineWidth=1.5
            path.stroke()
            return
        }
        let source=kind==1
        let color = source ? NSColor(srgbRed: 0.05, green: 0.69, blue: 0.96, alpha: 1)
                           : NSColor(srgbRed: 1, green: 0.79, blue: 0.02, alpha: 1)
        color.withAlphaComponent(source ? 0.26 : 0.42).setFill()
        bounds.fill()
        (source ? NSColor.systemBlue : NSColor.systemOrange).withAlphaComponent(0.95).setStroke()
        let path = NSBezierPath(rect: bounds.insetBy(dx: 0.85, dy: 0.85))
        path.lineWidth = 1.7
        path.stroke()
    }
}

@MainActor
final class TraceShading {
    private var panels: [TintPanel] = []
    private var expiration: Double = 0
    private var timer: Timer?
    private var previousCount = -1
    private let traceVisible: () -> Bool
    private let reportCount: (Int) -> Void
    private let local:Bool

    init(traceVisible: @escaping () -> Bool = { false },local:Bool=false,report: @escaping (Int) -> Void = { _ in }) {
        self.local=local
        self.traceVisible = traceVisible
        self.reportCount = report
    }

    private func report(_ count: Int) {
        guard count != previousCount else { return }
        previousCount = count
        reportCount(count)
    }

    private func newPanel() -> TintPanel {
        let panel = TintPanel(contentRect: .zero, styleMask: [.borderless, .nonactivatingPanel],
                              backing: .buffered, defer: false)
        panel.contentView = Tint(frame: .zero)
        panel.isOpaque = false
        panel.backgroundColor = .clear
        panel.hasShadow = false
        panel.ignoresMouseEvents = true
        panel.hidesOnDeactivate = false
        panel.isReleasedWhenClosed = false
        panel.isRestorable = false
        panel.level = .floating
        panel.collectionBehavior = [.transient, .ignoresCycle, .fullScreenAuxiliary, .moveToActiveSpace]
        return panel
    }

    private var canDisplay: Bool {
        guard Date().timeIntervalSince1970 * 1000 < expiration,
              let front=NSWorkspace.shared.frontmostApplication else { return false }
        if front.bundleIdentifier == "com.microsoft.Excel" { return true }
        return front.processIdentifier == ProcessInfo.processInfo.processIdentifier && traceVisible()
    }

    func clear() {
        timer?.invalidate()
        timer=nil
        expiration=0
        for panel in panels {
            panel.orderOut(nil)
            panel.close()
        }
        panels.removeAll()
        report(0)
    }

    // Geometry is the only data this renderer receives. Expires even if
    // Excel is busy, the task pane unloads or the local connection drops.
    @discardableResult func display(_ frame: TintFrame) -> Bool {
        guard frame.valid, !frame.areas.isEmpty else { clear(); return false }
        expiration = min(frame.until, Date().timeIntervalSince1970 * 1000 + (local ? 2350:1250))
        guard canDisplay, let top = NSScreen.screens.first?.frame.maxY else { clear(); return false }
        var count = 0
        for area in frame.areas {
            let rect = NSRect(x: CGFloat(area[0]), y: top - CGFloat(area[1]) - CGFloat(area[3]),
                              width: CGFloat(area[2]), height: CGFloat(area[3]))
            guard NSScreen.screens.contains(where: { $0.frame.intersects(rect) }) else { continue }
            if count == panels.count { panels.append(newPanel()) }
            let panel = panels[count]
            if panel.frame != rect { panel.setFrame(rect, display: false) }
            if let tint = panel.contentView as? Tint, tint.kind != area[4] || tint.local != local {
                tint.kind=area[4]
                tint.local=local
                tint.needsDisplay = true
            }
            if !panel.isVisible { panel.orderFrontRegardless() }
            count += 1
        }
        guard count > 0 else { clear(); return false }
        for panel in panels.dropFirst(count) where panel.isVisible { panel.orderOut(nil) }
        if timer == nil {
            let expiry=Timer(timeInterval:0.08,repeats:true) { [weak self] timer in
                // This timer is installed on RunLoop.main below.
                MainActor.assumeIsolated {
                    guard let self else { timer.invalidate(); return }
                    if !self.canDisplay { self.clear() }
                }
            }
            timer=expiry
            RunLoop.main.add(expiry,forMode:.common)
        }
        let shown=panels.prefix(count).filter { $0.isVisible }.count
        report(shown)
        return shown>0
    }

    #if PANEL_TEST
    func checkPassiveWindow() -> Bool {
        let panel=newPanel()
        defer { panel.close() }
        let invalid=TintFrame(until:Double.greatestFiniteMagnitude,areas:[[0,0,Int.max,2,0]])
        return !panel.canBecomeKey && !panel.canBecomeMain &&
            panel.ignoresMouseEvents && panel.styleMask.contains(.nonactivatingPanel) &&
            !panel.isVisible && !invalid.valid && !display(invalid) &&
            !display(TintFrame(until:0,areas:[[0,0,50,12,1]])) && panels.isEmpty && timer==nil
    }
    #endif
}

#if !FORMULA_TRACE_APP
private let portableOverlayService: Void = MainActor.assumeIsolated {
    let app = NSApplication.shared
    app.setActivationPolicy(.accessory)
    let overlay = TraceShading(report: { count in
        FileHandle.standardOutput.write(Data("\(count)\n".utf8))
    })
    overlay.clear()
    DispatchQueue.global(qos: .userInitiated).async {
        while let line = readLine() {
            let frame = try? JSONDecoder().decode(TintFrame.self, from: Data(line.utf8))
            DispatchQueue.main.async {
                if let frame { overlay.display(frame) } else { overlay.clear() }
            }
        }
        DispatchQueue.main.async { overlay.clear(); app.terminate(nil) }
    }
    app.run()
}
#endif
