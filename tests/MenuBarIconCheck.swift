import AppKit

// Exercise the native picker and workspace notifications without closing,
// launching or activating Excel, or changing the installed app's preferences.
@MainActor
func checkMenuBarIcon() {
    let domain = "FormulaTrace.Check."+UUID().uuidString
    let defaults = UserDefaults(suiteName:domain)!
    defer { defaults.removePersistentDomain(forName:domain) }
    let events = NotificationCenter()
    var running = false, front = false
    var visibility = [Bool]()
    var checks = 0
    func makeIcon() -> MenuBarIcon {
        MenuBarIcon(defaults:defaults,events:events,
                    excelRunning:{ checks += 1; return running },
                    excelInFront:{ checks += 1; return front },
                    display:{ visibility.append($0) })
    }
    func notify(_ name:Notification.Name) { events.post(name:name,object:nil) }
    func choose(_ picker:NSPopUpButton,_ title:String) {
        picker.selectItem(withTitle:title)
        precondition(picker.titleOfSelectedItem == title && picker.sendAction(picker.action,to:picker.target))
    }

    var icon: MenuBarIcon? = makeIcon()
    let picker = icon!.picker
    precondition(picker.titleOfSelectedItem == "While Excel is open")
    icon!.start()
    icon!.start()
    precondition(visibility == [false] && checks == 1)
    running = true
    notify(NSWorkspace.didLaunchApplicationNotification)
    for _ in 0..<60 { notify(NSWorkspace.didActivateApplicationNotification) }
    precondition(visibility == [false,true] && checks == 2)
    // Another Excel instance is still running.
    notify(NSWorkspace.didTerminateApplicationNotification)
    running = false
    notify(NSWorkspace.didTerminateApplicationNotification)
    precondition(visibility == [false,true,false])

    choose(picker,"When Excel is in front")
    running = true
    notify(NSWorkspace.didLaunchApplicationNotification)
    precondition(visibility.count == 3)
    front = true
    notify(NSWorkspace.didActivateApplicationNotification)
    notify(NSWorkspace.didActivateApplicationNotification)
    front = false
    notify(NSWorkspace.didActivateApplicationNotification)
    precondition(visibility.suffix(2) == [true,false] && visibility.count == 5)
    icon = nil
    front = true
    notify(NSWorkspace.didActivateApplicationNotification)
    precondition(visibility.count == 5)

    let restored = makeIcon()
    precondition(restored.picker.titleOfSelectedItem == "When Excel is in front")
    restored.start()
    front = false
    notify(NSWorkspace.didWakeNotification)
    precondition(visibility.suffix(2) == [true,false] && visibility.count == 7)
    choose(restored.picker,"Always")
    running = false
    notify(NSWorkspace.didTerminateApplicationNotification)
    precondition(visibility.last == true)
    choose(restored.picker,"Never")
    running = true
    front = true
    notify(NSWorkspace.didActivateApplicationNotification)
    precondition(visibility.last == false && visibility.count == 9)
    choose(restored.picker,"While Excel is open")
    running = false
    front = false
    notify(NSWorkspace.sessionDidBecomeActiveNotification)
    precondition(visibility.suffix(2) == [true,false] && visibility.count == 11)
    print("Verified the settings picker, login, Excel launch, last quit, focus, wake, session resume, saved mode and observer cleanup.")
}
