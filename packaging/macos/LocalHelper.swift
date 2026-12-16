import Foundation
import Security

struct HelperMessage: Decodable {
    let event: String
    let status: String?
    let expires: String?
    let action: String?
    let hash: String?
    let token: String?
    let value: String?
}

private struct Answer: Encodable {
    let ok: Bool
    var value: String? = nil
}

// Login uses read-only, non-interactive Keychain access. A changed signature
// or a locked keychain must never start a loop of background prompts.
private final class Vault {
    private let mode: String
    private var readAttempted = false
    private var scratch: [String:String] = [:]
    init(_ mode: String) { self.mode = mode }

    func answer(_ msg: HelperMessage) -> Data {
        var answer = reply(msg)
        if mode == "diagnose", msg.action == "drop", !scratch.isEmpty { answer = Answer(ok:false) }
        var data = (try? JSONEncoder().encode(answer)) ?? Data(#"{"ok":false}"#.utf8)
        data.append(10)
        return data
    }

    private func reply(_ msg: HelperMessage) -> Answer {
        let no = Answer(ok:false)
        guard let hash = msg.hash, hash.utf8.count == 64,
              hash.utf8.allSatisfy({ (48...57).contains($0) || (65...70).contains($0) }),
              let action = msg.action, ["get","put","drop"].contains(action) else { return no }
        let writing = mode == "setup" || mode == "renew"
        if action == "put" {
            guard let value = msg.value, value.hasPrefix("-----BEGIN PRIVATE KEY-----"),
                  value.utf8.count < 6000, writing || mode == "diagnose" else { return no }
        }
        // Never retry an interactive read in a single helper launch.
        if action == "get" && mode != "diagnose" {
            guard !readAttempted else { return no }
            readAttempted = true
        }
        if mode == "diagnose" {
            if action == "put" { scratch[hash] = msg.value }
            if action == "drop" { scratch.removeValue(forKey:hash) }
            return Answer(ok:true, value:action == "get" ? scratch[hash] : nil)
        }
        let quiet = mode == "start" || mode == "preflight"
        guard (action == "get" && (quiet || mode == "authorize" || writing)) ||
              (action == "put" && writing) ||
              (action == "drop" && (writing || mode == "remove")) else { return no }

        // The file-based login keychain accepts ad hoc builds and supports an
        // explicit search list. Never add this key to iCloud or a system domain.
        // LAContext.interactionNotAllowed alone does not suppress prompts from
        // the file-based login Keychain. Disable UI for this process only while
        // it performs a quiet read. Refuse to read if suppression is unavailable.
        var previous = DarwinBoolean(false)
        if quiet {
            guard SecKeychainGetUserInteractionAllowed(&previous) == errSecSuccess,
                  SecKeychainSetUserInteractionAllowed(false) == errSecSuccess else { return no }
        }
        defer { if quiet { _ = SecKeychainSetUserInteractionAllowed(previous.boolValue) } }
        var login: SecKeychain?
        let path = NSHomeDirectory() + "/Library/Keychains/login.keychain-db"
        guard SecKeychainOpen(path, &login) == errSecSuccess, let login else { return no }
        let service = "io.github.noahsilv.formulatrace.localhost"
        var query: [String:Any] = [
            kSecClass as String:kSecClassGenericPassword,
            kSecAttrService as String:service,
            kSecAttrAccount as String:hash
        ]
        if action == "put", let value = msg.value {
            query[kSecUseKeychain as String] = login
            query[kSecAttrLabel as String] = "Formula Trace for Excel localhost key"
            query[kSecValueData as String] = Data(value.utf8)
            return Answer(ok:SecItemAdd(query as CFDictionary, nil) == errSecSuccess)
        }
        query[kSecMatchSearchList as String] = [login]
        if action == "drop" {
            let status = SecItemDelete(query as CFDictionary)
            return Answer(ok:status == errSecSuccess || status == errSecItemNotFound)
        }
        // A single targeted read of this service and certificate fingerprint.
        // The compatibility layer for SecItemCopyMatching can read the same
        // protected data twice, asking for two one-off approvals on upgrades.
        var length: UInt32 = 0
        var buffer: UnsafeMutableRawPointer?
        let status = SecKeychainFindGenericPassword(login, UInt32(service.utf8.count), service,
            UInt32(hash.utf8.count), hash, &length, &buffer, nil)
        guard status == errSecSuccess, let buffer else { return no }
        defer { SecKeychainItemFreeContent(nil, buffer) }
        guard length > 0 && length < 6000,
              let value = String(bytes:UnsafeRawBufferPointer(start:buffer,count:Int(length)),encoding:.utf8),
              value.hasPrefix("-----BEGIN PRIVATE KEY-----") else { return no }
        return Answer(ok:true, value:value)
    }
}

final class LocalHelper {
    private let task = Process()
    private let input = Pipe()
    private let output = Pipe()
    let mode: String
    init(_ mode: String) { self.mode = mode }

    func stop() { try? input.fileHandleForWriting.close() }

    // UI messages travel only after the initial vault exchange has ended.
    // Each reply is a small, fixed action. No worksheet data returns here.
    func panelAction(_ token:String, _ value:String) {
        reply("panel",token,value)
    }

    func tintResult(_ token:String,visible:Bool) {
        reply("tint",token,visible ? "visible" : "hidden")
    }

    private func reply(_ event:String,_ token:String,_ value:String) {
        guard value.utf8.count<=300,
              let message = try? JSONSerialization.data(withJSONObject:["event":event,"token":token,"value":value]) else { return }
        try? input.fileHandleForWriting.write(contentsOf:message+Data([10]))
    }

    // Called off the main thread. stdout is a private JSON pipe with no logging.
    // Closing stdin stops the server. Its owner then clears the tint.
    func run(_ received: (HelperMessage) -> Void) -> Bool {
        guard let resources = Bundle.main.resourceURL,
              ["diagnose","setup","start","authorize","renew","remove","preflight"].contains(mode) else { return false }
        let vault = Vault(mode)
        task.executableURL = Bundle.main.bundleURL.appendingPathComponent("Contents/Helpers/node")
        task.currentDirectoryURL = resources
        task.arguments = [resources.appendingPathComponent("scripts/mac-direct.mjs").path, mode]
        task.environment = ["HOME":NSHomeDirectory(), "PATH":"/usr/bin:/bin:/usr/sbin:/sbin",
                            "TMPDIR":NSTemporaryDirectory(), "LANG":"en_US.UTF-8"]
        task.standardInput = input
        task.standardOutput = output
        task.standardError = FileHandle.nullDevice
        var buffer = Data()
        var ready = false
        do {
            try task.run()
            let reader = output.fileHandleForReading
            while true {
                let chunk = reader.availableData
                if chunk.isEmpty { break }
                buffer.append(chunk)
                guard buffer.count <= (ready ? 4_100_000 : 16384) else { stop(); break }
                while let end = buffer.firstIndex(of:10) {
                    let event = try JSONDecoder().decode(HelperMessage.self, from:buffer[..<end])
                    buffer.removeSubrange(...end)
                    if event.event == "vault" {
                        guard !ready else { stop(); return false }
                        try input.fileHandleForWriting.write(contentsOf:vault.answer(event))
                    } else {
                        if (event.event == "panel" || event.event == "tint") && !ready { continue }
                        if event.event == "ready" { ready = true }
                        received(event)
                    }
                }
            }
        } catch {
            stop()
            if task.isRunning { task.waitUntilExit() }
            return false
        }
        stop()
        task.waitUntilExit()
        return task.terminationStatus == 0
    }
}
