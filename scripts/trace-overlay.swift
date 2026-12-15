// Formula Trace's click-through cell tint. The input is geometry only, in
// Excel's top-left screen coordinates. No screen capture or input monitoring.
import AppKit

private struct Frame: Decodable {
    let until: Double
    let areas: [[Int]]
}

private final class Tint: NSView {
    var source = false
    override func draw(_ dirtyRect: NSRect) {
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

private final class Overlay {
    private var panels: [NSPanel] = []
    private var expiration: Double = 0
    private var previousCount = -1
    // Only the direct install supplies its own launcher PID. The portable
    // launcher continues to draw exclusively when Excel is in front.
    private let launcher = CommandLine.arguments.count == 2 ? pid_t(CommandLine.arguments[1]) : nil

    func report() {
        let visible = panels.filter { $0.isVisible }.count
        guard visible != previousCount else { return }
        previousCount = visible
        FileHandle.standardOutput.write(Data("\(visible)\n".utf8))
    }

    private func newPanel() -> NSPanel {
        let panel = NSPanel(contentRect: .zero, styleMask: [.borderless, .nonactivatingPanel],
                            backing: .buffered, defer: false)
        panel.contentView = Tint(frame: .zero)
        panel.isOpaque = false
        panel.backgroundColor = .clear
        panel.hasShadow = false
        panel.ignoresMouseEvents = true
        panel.hidesOnDeactivate = false
        panel.isReleasedWhenClosed = false
        panel.level = .floating
        panel.collectionBehavior = [.transient, .ignoresCycle, .fullScreenAuxiliary, .moveToActiveSpace]
        return panel
    }

    private var canDisplay: Bool {
        guard Date().timeIntervalSince1970 * 1000 < expiration,
              let front=NSWorkspace.shared.frontmostApplication else { return false }
        if front.bundleIdentifier == "com.microsoft.Excel" { return true }
        // The compact explorer is now a key window. It must not suppress
        // the tint underneath it or draw on another app's windows.
        return launcher != nil && front.processIdentifier == launcher &&
            front.bundleIdentifier == "io.github.noahsilv.formulatrace"
    }

    func expire() {
        if !canDisplay { clear() }
    }

    func clear() {
        expiration = 0
        for panel in panels where panel.isVisible { panel.orderOut(nil) }
        report()
    }

    func display(_ frame: Frame) {
        expiration = min(frame.until, Date().timeIntervalSince1970 * 1000 + 1.25 * 1000)
        guard canDisplay, let top = NSScreen.screens.first?.frame.maxY else { clear(); return }
        var count = 0
        for area in frame.areas.prefix(24) where area.count == 5 {
            let rect = NSRect(x: CGFloat(area[0]), y: top - CGFloat(area[1]) - CGFloat(area[3]),
                              width: CGFloat(area[2]), height: CGFloat(area[3]))
            guard !rect.isEmpty, NSScreen.screens.contains(where: { $0.frame.intersects(rect) }) else { continue }
            if count == panels.count { panels.append(newPanel()) }
            let panel = panels[count]
            if panel.frame != rect { panel.setFrame(rect, display: false) }
            if let tint = panel.contentView as? Tint, tint.source != (area[4] == 1) {
                tint.source = area[4] == 1
                tint.needsDisplay = true
            }
            if !panel.isVisible { panel.orderFrontRegardless() }
            count += 1
        }
        for panel in panels.dropFirst(count) where panel.isVisible { panel.orderOut(nil) }
        report()
    }
}

let app = NSApplication.shared
app.setActivationPolicy(.accessory)
private let overlay = Overlay()
let timer = Timer(timeInterval: 0.08, repeats: true) { _ in overlay.expire() }
RunLoop.main.add(timer, forMode: .common)
overlay.report()
DispatchQueue.global(qos: .userInitiated).async {
    while let line = readLine() {
        let frame = try? JSONDecoder().decode(Frame.self, from: Data(line.utf8))
        DispatchQueue.main.async {
            if let frame = frame { overlay.display(frame) } else { overlay.clear() }
        }
    }
    DispatchQueue.main.async { overlay.clear(); app.terminate(nil) }
}
app.run()
