import AppKit

// Use standard toolbar items. AppKit supplies Liquid Glass on macOS 26+
// and adapts the controls to older systems, appearance and accessibility.
// The content below the toolbar remains opaque. No screen sampling needed.
@MainActor
final class TraceToolbar: NSObject, NSToolbarDelegate {
    enum Command: String {
        case inputs, dependents, back, highlight, tree, sidebar, window, escape
    }
    private let directionID = NSToolbarItem.Identifier("FormulaTrace.direction")
    private let viewID = NSToolbarItem.Identifier("FormulaTrace.view")
    private let actionsID = NSToolbarItem.Identifier("FormulaTrace.actions")
    private let perform: (Command) -> Void
    private var commands: [Command:NSMenuItem] = [:]
    private lazy var direction: NSToolbarItemGroup = {
        let titles = ["Precedents", "Dependents"]
        let item = NSToolbarItemGroup(itemIdentifier:directionID, titles:titles,
            selectionMode:.selectOne, labels:titles, target:self, action:#selector(switchDirection(_:)))
        item.label = "Trace direction"
        item.toolTip = "Precedents (⌃Q) or Dependents (⌃⇧Q)"
        item.isBordered = true
        item.autovalidates = false
        // On macOS 26 the automatic group can push both menus into
        // overflow before AppKit decides to collapse the direction picker.
        item.controlRepresentation = .collapsed
        item.visibilityPriority = .high
        item.selectedIndex = 0
        return item
    }()

    init(perform: @escaping (Command) -> Void) { self.perform = perform }

    func install(on window: NSWindow) {
        let bar = NSToolbar(identifier:"FormulaTrace.explorer")
        bar.allowsUserCustomization = false
        bar.autosavesConfiguration = false
        bar.displayMode = .iconOnly
        bar.delegate = self
        window.toolbarStyle = .unified
        window.toolbar = bar
        bar.isVisible = true
    }

    private var compact:Bool?

    private func hasControls(_ items:[NSToolbarItem]) -> Bool {
        items.contains(where:{ $0 === direction }) &&
        items.contains(where:{ $0.itemIdentifier == viewID }) &&
        items.contains(where:{ $0.itemIdentifier == actionsID })
    }

    func fit(in window:NSWindow) {
        let narrow=window.frame.width<580
        // Only measure when entering a size class. A title change can
        // itself cause layout while the user drags a window edge.
        guard compact != narrow else { return }
        compact=narrow
        direction.controlRepresentation=narrow ? .collapsed : .automatic
        window.titleVisibility = .visible
        window.contentView?.superview?.layoutSubtreeIfNeeded()
        // AppKit may move every item into overflow together.
        if !hasControls(window.toolbar?.visibleItems ?? []) {
            // Some versions of AppKit reserve more space for the title.
            // Keep the window and accessibility name, yield its visual
            // space to the controls, and try the title again on widening.
            window.titleVisibility = .hidden
            window.contentView?.superview?.layoutSubtreeIfNeeded()
        }
    }

    static var canUseGlass: Bool {
        #if compiler(>=6.2)
        if #available(macOS 26.0, *) {
            return !NSWorkspace.shared.accessibilityDisplayShouldReduceTransparency &&
                   !NSWorkspace.shared.accessibilityDisplayShouldIncreaseContrast
        }
        #endif
        return false
    }

    // Both windows use AppKit's title bar and toolbar controls. The single
    // regular glass view ends where the opaque settings or workbook UI starts.
    static func place(_ content:NSView, in window:NSWindow, allowGlass:Bool = true) {
        #if compiler(>=6.2)
        guard #available(macOS 26.0, *), allowGlass, canUseGlass else {
            window.contentView=content
            return
        }
        let size=window.frame.size
        let minimum=window.contentMinSize
        let barHeight=window.frame.height-window.contentLayoutRect.height
        window.styleMask.insert(.fullSizeContentView)
        window.titlebarAppearsTransparent=true
        window.isOpaque=false
        window.backgroundColor = .clear
        window.titlebarSeparatorStyle = .none
        window.contentMinSize=NSSize(width:minimum.width,height:minimum.height+barHeight)
        window.setContentSize(size)
        let root=NSView(frame:NSRect(origin:.zero,size:size))
        window.contentView=root
        let effect=NSGlassEffectView()
        effect.style = .regular
        effect.cornerRadius=0
        effect.contentView=NSView()
        effect.translatesAutoresizingMaskIntoConstraints=false
        content.translatesAutoresizingMaskIntoConstraints=false
        root.addSubview(effect)
        root.addSubview(content)
        let boundary=(window.contentLayoutGuide as? NSLayoutGuide)?.topAnchor
        let top=boundary.map { content.topAnchor.constraint(equalTo:$0) }
            ?? content.topAnchor.constraint(equalTo:root.topAnchor,constant:barHeight)
        NSLayoutConstraint.activate([
            effect.leadingAnchor.constraint(equalTo:root.leadingAnchor),
            effect.trailingAnchor.constraint(equalTo:root.trailingAnchor),
            effect.topAnchor.constraint(equalTo:root.topAnchor),
            effect.bottomAnchor.constraint(equalTo:content.topAnchor),
            top,content.leadingAnchor.constraint(equalTo:root.leadingAnchor),
            content.trailingAnchor.constraint(equalTo:root.trailingAnchor),
            content.bottomAnchor.constraint(equalTo:root.bottomAnchor)
        ])
        root.layoutSubtreeIfNeeded()
        #else
        window.contentView=content
        #endif
    }

    func toolbarDefaultItemIdentifiers(_ toolbar:NSToolbar) -> [NSToolbarItem.Identifier] {
        [.flexibleSpace, directionID, .flexibleSpace, viewID, actionsID]
    }

    func toolbarAllowedItemIdentifiers(_ toolbar:NSToolbar) -> [NSToolbarItem.Identifier] {
        [directionID, viewID, actionsID, .flexibleSpace]
    }

    func toolbar(_ toolbar:NSToolbar, itemForItemIdentifier id:NSToolbarItem.Identifier,
                 willBeInsertedIntoToolbar flag:Bool) -> NSToolbarItem? {
        if id == directionID { return direction }
        guard id == viewID || id == actionsID else { return nil }
        let view = id == viewID
        let name = view ? "Open traces in" : "More trace actions"
        let item = NSMenuToolbarItem(itemIdentifier:id)
        item.image = NSImage(systemSymbolName:view ? "sidebar.right" : "ellipsis", accessibilityDescription:name)
        item.label = name
        item.toolTip = view ? "Open traces in the right pane or floating window" : name
        item.isBordered = true
        item.showsIndicator = false
        item.autovalidates = false
        item.isEnabled = true
        let menu = NSMenu(title:name)
        menu.autoenablesItems = false
        func add(_ action:Command, _ title:String, _ symbol:String? = nil, enabled:Bool = true) {
            let entry = NSMenuItem(title:title,action:#selector(choose(_:)),keyEquivalent:"")
            entry.target = self
            entry.representedObject = action.rawValue
            entry.isEnabled = enabled
            if let symbol { entry.image = NSImage(systemSymbolName:symbol,accessibilityDescription:nil) }
            menu.addItem(entry)
            if flag { commands[action] = entry }
        }
        if view {
            menu.addItem(.sectionHeader(title:name))
            add(.sidebar, "Right pane", "sidebar.right")
            add(.window, "Floating window", "macwindow")
            menu.items.last?.state = .on
        } else {
            add(.back, "Back", "arrow.uturn.backward", enabled:false)
            add(.highlight, "Highlight refs", "highlighter", enabled:false)
            add(.tree, "Formula tree", "list.bullet.indent")
            menu.addItem(.separator())
            add(.escape, "Close and return", "escape")
        }
        item.menu = menu
        return item
    }

    @objc private func switchDirection(_ sender:Any) {
        let selected = direction.selectedIndex
        if selected == 0 || selected == 1 { perform(selected == 0 ? .inputs : .dependents) }
    }

    @objc private func choose(_ sender:NSMenuItem) {
        guard sender.isEnabled, let name = sender.representedObject as? String,
              let command = Command(rawValue:name), commands[command] === sender else { return }
        perform(command)
    }

    // Only UI flags come back from the local renderer. Navigation remains
    // owned by the original workbook and never passes through a new channel.
    func update(_ flags:[String:Any]) {
        let dependents = flags["dependents"] as? Bool == true
        let next = dependents ? 1 : 0
        if direction.selectedIndex != next { direction.selectedIndex = next }
        commands[.back]?.isEnabled = flags["back"] as? Bool == true
        commands[.highlight]?.isEnabled = flags["canHighlight"] as? Bool == true
        commands[.highlight]?.title = flags["highlight"] as? Bool == true ? "Clear highlight" : "Highlight refs"
        commands[.tree]?.isEnabled = !dependents
        commands[.tree]?.state = flags["tree"] as? Bool == true ? .on : .off
    }

    #if PANEL_TEST
    func fits(in window:NSWindow) -> Bool {
        // Lay out the title bar even though this test panel stays offscreen.
        window.contentView?.superview?.layoutSubtreeIfNeeded()
        guard let toolbar=window.toolbar, toolbar.isVisible else { return false }
        let visible=toolbar.visibleItems ?? []
        print("Native toolbar at",window.frame.size,"title",window.titleVisibility == .visible,
              "visible",visible.map { $0.itemIdentifier.rawValue })
        return window.title=="Formula Trace" && hasControls(visible) &&
            direction.controlRepresentation == (window.frame.width<580 ? .collapsed : .automatic)
    }

    // Dispatch only to this offscreen toolbar. No global events or workbook.
    func checkControls(in window:NSWindow) -> Bool {
        guard fits(in:window), let toolbar=window.toolbar,
              let mode = toolbar.items.first(where:{ $0.itemIdentifier == viewID }) as? NSMenuToolbarItem,
              let actions = toolbar.items.first(where:{ $0.itemIdentifier == actionsID }) as? NSMenuToolbarItem,
              mode.image != nil, actions.image != nil, let select = direction.action,
              let sidebar = commands[.sidebar], let highlight = commands[.highlight],
              let tree = commands[.tree], let back = commands[.back],
              commands[.window]?.state == .on, commands[.escape] != nil else { return false }
        func use(_ entry:NSMenuItem) -> Bool {
            guard let menu=entry.menu, entry.isEnabled, menu.index(of:entry)>=0 else { return false }
            menu.performActionForItem(at:menu.index(of:entry))
            return true
        }
        update(["dependents":true])
        guard direction.selectedIndex==1, !back.isEnabled, !highlight.isEnabled, !tree.isEnabled,
              NSApp.sendAction(select,to:direction.target,from:direction) else { return false }
        update(["dependents":false,"tree":true,"canHighlight":true,"highlight":true,"back":true])
        return direction.selectedIndex==0 && tree.state == .on && highlight.title=="Clear highlight" &&
            NSApp.sendAction(select,to:direction.target,from:direction) &&
            use(back) && use(highlight) && use(tree) && use(sidebar)
    }
    #endif
}
