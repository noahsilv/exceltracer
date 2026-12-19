import AppKit

// Only the menu bar icon follows Excel. The HTTPS listener, shortcuts and
// trace window must survive a switch to another app or a restart of Excel.
@MainActor
final class MenuBarIcon: NSObject {
    private enum Mode: String, CaseIterable {
        case excelOpen, excelFront, always, never
        var title: String {
            switch self {
            case .excelOpen: return "While Excel is open"
            case .excelFront: return "When Excel is in front"
            case .always: return "Always"
            case .never: return "Never"
            }
        }
    }

    private static let key = "menuBarIconMode"
    private nonisolated static let excel = "com.microsoft.Excel"
    private let defaults: UserDefaults
    private let events: NotificationCenter
    private let excelRunning: () -> Bool
    private let excelInFront: () -> Bool
    private let display: (Bool) -> Void
    private var mode: Mode
    private var shown: Bool?
    let picker = NSPopUpButton(frame:.zero,pullsDown:false)

    init(defaults: UserDefaults = .standard,
         events: NotificationCenter = NSWorkspace.shared.notificationCenter,
         excelRunning: @escaping () -> Bool = {
             NSRunningApplication.runningApplications(withBundleIdentifier:MenuBarIcon.excel).contains { !$0.isTerminated }
         },
         excelInFront: @escaping () -> Bool = {
             NSWorkspace.shared.frontmostApplication?.bundleIdentifier == MenuBarIcon.excel
         },
         display: @escaping (Bool) -> Void) {
        self.defaults = defaults
        self.events = events
        self.excelRunning = excelRunning
        self.excelInFront = excelInFront
        self.display = display
        mode = Mode(rawValue:defaults.string(forKey:Self.key) ?? "") ?? .excelOpen
        super.init()
        picker.addItems(withTitles:Mode.allCases.map(\.title))
        picker.selectItem(withTitle:mode.title)
        picker.setAccessibilityLabel("Menu bar icon")
        picker.toolTip = "Hiding the icon keeps Formula Trace running. Reopen the app in Finder to change this setting."
        picker.target = self
        picker.action = #selector(changeMode)
    }

    func start() {
        guard shown == nil else { return }
        for event in [NSWorkspace.didLaunchApplicationNotification, NSWorkspace.didTerminateApplicationNotification,
                      NSWorkspace.didActivateApplicationNotification, NSWorkspace.didWakeNotification,
                      NSWorkspace.sessionDidBecomeActiveNotification] {
            events.addObserver(self,selector:#selector(workspaceChanged(_:)),name:event,object:nil)
        }
        refresh()
    }

    deinit { events.removeObserver(self) }

    @objc private func changeMode() {
        let index = picker.indexOfSelectedItem
        guard Mode.allCases.indices.contains(index) else { return }
        mode = Mode.allCases[index]
        defaults.set(mode.rawValue,forKey:Self.key)
        refresh()
    }

    @objc private func workspaceChanged(_ event: Notification) {
        if mode == .always || mode == .never { return }
        if event.name == NSWorkspace.didActivateApplicationNotification && mode != .excelFront { return }
        if event.name == NSWorkspace.didLaunchApplicationNotification ||
           event.name == NSWorkspace.didTerminateApplicationNotification,
           let app = event.userInfo?[NSWorkspace.applicationUserInfoKey] as? NSRunningApplication,
           app.bundleIdentifier != Self.excel { return }
        refresh()
    }

    private func refresh() {
        let visible: Bool
        switch mode {
        case .excelOpen: visible = excelRunning()
        case .excelFront: visible = excelInFront()
        case .always: visible = true
        case .never: visible = false
        }
        guard shown != visible else { return }
        shown = visible
        display(visible)
    }
}
