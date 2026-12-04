import AppKit
import WebKit
import Foundation
import Security
import Darwin

struct Mapping: Codable, Equatable {
    var label: String
    var folder: String
    var sheet: String
    var cell: String
    func migratingLegacyTarget() -> Mapping {
        guard sheet.trimmingCharacters(in: .whitespacesAndNewlines).caseInsensitiveCompare("Kalan Slayt") == .orderedSame else { return self }
        var result = self
        result.sheet = "Slayt Takip"
        let address = cell.trimmingCharacters(in: .whitespacesAndNewlines)
            .replacingOccurrences(of: "$", with: "").uppercased()
        if address.range(of: #"^[BC]([2-9]|1[0-5])$"#, options: .regularExpression) != nil {
            result.cell = (address.hasPrefix("B") ? "C" : "D") + String(address.dropFirst())
        }
        return result
    }

}
struct Settings: Codable {
    var endpoint = "https://script.google.com/macros/s/AKfycbxvB3XX49hoNbqNmujNsfjYNJIFfcKQT3zKIgPZMDcniWv41R-08hnp20z0znbNPL6p8Q/exec"
    var startAtLogin: Bool?
    var intervalMinutes: Int?
    var token: String?
    var mappings: [Mapping] = []
}
private struct AppsScriptReply: Decodable {
    let ok: Bool
    let error: String?

    private enum CodingKeys: String, CodingKey { case ok, error }

    init(from decoder: Decoder) throws {
        let fields = try decoder.container(keyedBy: CodingKeys.self)
        ok = try fields.decode(Bool.self, forKey: .ok)
        error = try? fields.decode(String.self, forKey: .error)
    }
}
struct MappingBundle: Codable { var format: String; var version: Int; var mappings: [Mapping] }
struct ScanResult { let files: [String]; let skipped: [String]; var count: Int { files.count } }

final class AppDelegate: NSObject, NSApplicationDelegate, WKScriptMessageHandler {
    private var window: NSWindow!
    private var webView: WKWebView!
    private var settings = Settings()
    private let logLock = NSLock()
    private var scanning = false
    private var hasToken = false
    private var menuItem: NSStatusItem!
    private let scanStatus = NSMenuItem()
    private let loginItem = NSMenuItem()
    private let intervalItem = NSMenuItem()
    private var timer: Timer?
    private var due = Date.distantPast
    private var minutes: Int { min(1440, max(1, settings.intervalMinutes ?? 60)) }
    private var backgroundLaunch: Bool { CommandLine.arguments.contains("--background") }
    private var instanceLock: Int32 = -1
    private let tokenQuery: [String: Any] = [
        kSecClass as String: kSecClassGenericPassword,
        kSecAttrService as String: "PPTXSayaci",
        kSecAttrAccount as String: "Apps Script"
    ]
    private var configURL: URL {
        let base = FileManager.default.urls(for: .applicationSupportDirectory, in: .userDomainMask).first!
        return base.appendingPathComponent("PPTX Sayacı", isDirectory: true).appendingPathComponent("config.json")
    }
    private var logURL: URL { configURL.deletingLastPathComponent().appendingPathComponent("scan.log") }

    func applicationDidFinishLaunching(_ notification: Notification) {
        do {
            let directory = configURL.deletingLastPathComponent()
            try FileManager.default.createDirectory(at: directory, withIntermediateDirectories: true, attributes: nil)
            instanceLock = open(directory.appendingPathComponent("instance.lock").path, O_CREAT | O_RDWR, mode_t(S_IRUSR | S_IWUSR))
            guard instanceLock >= 0 else { throw POSIXError(.EACCES) }
            guard flock(instanceLock, LOCK_EX | LOCK_NB) == 0 else {
                if errno != EWOULDBLOCK { throw POSIXError(POSIXErrorCode(rawValue: errno) ?? .EIO) }
                if !backgroundLaunch {
                    DistributedNotificationCenter.default().postNotificationName(
                        Notification.Name("PPTXSayaci.ShowWindow"), object: nil, userInfo: nil, deliverImmediately: true)
                }
                NSApp.terminate(nil)
                return
            }
        } catch {
            alert("PPTX Sayacı başlatılamadı", error.localizedDescription)
            NSApp.terminate(nil)
            return
        }
        loadSettings()
        buildWindow()
        installMenu()
        DistributedNotificationCenter.default().addObserver(self, selector: #selector(reopenWindow(_:)),
            name: Notification.Name("PPTXSayaci.ShowWindow"), object: nil)
        NSWorkspace.shared.notificationCenter.addObserver(self, selector: #selector(wokeUp(_:)),
            name: NSWorkspace.didWakeNotification, object: nil)
        do { try configureLogin(settings.startAtLogin ?? true) }
        catch { alert("Oturum açılışında başlatma ayarlanamadı", error.localizedDescription) }
        runScheduledScan()
    }

    private var agentURL: URL {
        FileManager.default.homeDirectoryForCurrentUser
            .appendingPathComponent("Library/LaunchAgents/tr.pptxsayaci.mac.plist")
    }

    private func configureLogin(_ enabled: Bool) throws {
        let fm = FileManager.default
        if enabled {
            let program = configURL.deletingLastPathComponent().appendingPathComponent("PPTX Sayacı Mac")
            let job: [String: Any] = ["Label": "tr.pptxsayaci.mac", "ProgramArguments": [program.path, "--background"],
                                      "RunAtLoad": true, "LimitLoadToSessionType": "Aqua"]
            let data = try PropertyListSerialization.data(fromPropertyList: job, format: .xml, options: 0)
            if (try? Data(contentsOf: agentURL)) != data {
                try fm.createDirectory(at: agentURL.deletingLastPathComponent(), withIntermediateDirectories: true)
                try data.write(to: agentURL, options: .atomic)
            }
        } else if fm.fileExists(atPath: agentURL.path) {
            try fm.removeItem(at: agentURL)
        }
        loginItem.state = enabled ? .on : .off
    }

    private func installMenu() {
        menuItem = NSStatusBar.system.statusItem(withLength: NSStatusItem.variableLength)
        menuItem.button?.title = "PPTX"
        let menu = NSMenu()
        scanStatus.title = "İlk kontrol bekleniyor"
        menu.addItem(scanStatus)
        let openItem = menu.addItem(withTitle: "Pencereyi aç", action: #selector(showWindow), keyEquivalent: "")
        openItem.target = self
        intervalItem.target = self
        intervalItem.action = #selector(changeInterval)
        menu.addItem(intervalItem)
        loginItem.title = "Oturum açıldığında başlat"
        loginItem.target = self
        loginItem.action = #selector(toggleLogin)
        menu.addItem(loginItem)
        menu.addItem(.separator())
        let quit = menu.addItem(withTitle: "Çıkış", action: #selector(NSApplication.terminate(_:)), keyEquivalent: "")
        quit.target = NSApp
        menuItem.menu = menu
    }

    @objc private func toggleLogin() {
        let previous = settings.startAtLogin
        let enabled = loginItem.state != .on
        do {
            settings.startAtLogin = enabled
            try persist()
            try configureLogin(enabled)
        } catch {
            settings.startAtLogin = previous
            try? persist()
            alert("Başlangıç ayarı kaydedilemedi", error.localizedDescription)
        }
    }

    @objc private func changeInterval() {
        let prompt = NSAlert()
        prompt.messageText = "Tarama aralığı (1–1440 dakika)"
        let field = NSTextField(frame: NSRect(x: 0, y: 0, width: 130, height: 24))
        field.stringValue = String(minutes)
        prompt.accessoryView = field
        prompt.window.initialFirstResponder = field
        prompt.addButton(withTitle: "Kaydet")
        prompt.addButton(withTitle: "İptal")
        guard prompt.runModal() == .alertFirstButtonReturn else { return }
        guard let value = Int(field.stringValue), (1...1440).contains(value) else {
            alert("Tarama aralığı geçersiz", "1 ile 1440 arasında tam dakika gir."); return
        }
        let previous = settings.intervalMinutes
        settings.intervalMinutes = value
        do { try persist(); scheduleNextScan(); refreshPage() }
        catch { settings.intervalMinutes = previous; alert("Tarama aralığı kaydedilemedi", error.localizedDescription) }
    }

    @objc private func showWindow() {
        if window.isMiniaturized { window.deminiaturize(nil) }
        window.makeKeyAndOrderFront(nil)
        NSApp.activate(ignoringOtherApps: true)
    }

    @objc private func reopenWindow(_ notification: Notification) { showWindow() }

    @objc private func wokeUp(_ notification: Notification) {
        if Date() >= due { runScheduledScan() }
    }

    private func scheduleNextScan() {
        timer?.invalidate()
        intervalItem.title = "Tarama aralığı: \(minutes) dakika…"
        due = Date().addingTimeInterval(TimeInterval(minutes * 60))
        let next = Timer(fire: due, interval: 0, repeats: false) { [weak self] _ in self?.runScheduledScan() }
        timer = next
        RunLoop.main.add(next, forMode: .common)
    }

    private func runScheduledScan() {
        scheduleNextScan()
        guard !scanning else { return }
        guard !settings.mappings.isEmpty else { scanStatus.title = "Klasör eşleştirmesi bekleniyor"; return }
        startScan(indices: Array(settings.mappings.indices), automatic: true)
    }

    func applicationWillTerminate(_ notification: Notification) {
        timer?.invalidate()
        if instanceLock >= 0 { close(instanceLock) }
    }
    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool { false }

    private func buildWindow() {
        window = NSWindow(contentRect: NSRect(x: 0, y: 0, width: 1180, height: 800), styleMask: [.titled, .closable, .miniaturizable, .resizable], backing: .buffered, defer: false)
        window.isReleasedWhenClosed = false
        window.title = "PPTX Sayacı"
        window.appearance = NSAppearance(named: .aqua)
        window.center()
        let configuration = WKWebViewConfiguration()
        configuration.userContentController.add(self, name: "host")
        webView = WKWebView(frame: window.contentView!.bounds, configuration: configuration)
        webView.autoresizingMask = [.width, .height]
        window.contentView?.addSubview(webView)
        let root = configURL.deletingLastPathComponent().appendingPathComponent("Arayuz", isDirectory: true)
        let page = root.appendingPathComponent("PPTX_Sayaci_UI.html")
        webView.loadFileURL(page, allowingReadAccessTo: root)
        if !backgroundLaunch { showWindow() }
    }

    private func loadSettings() {
        do {
            if FileManager.default.fileExists(atPath: configURL.path) {
                let data = try Data(contentsOf: configURL)
                settings = try JSONDecoder().decode(Settings.self, from: data)
                let original = settings.mappings
                settings.mappings = original.map { $0.migratingLegacyTarget() }
                if let legacyToken = settings.token, !legacyToken.isEmpty {
                    if try readToken() == nil { try storeToken(legacyToken) }
                    settings.token = nil
                    try persist()
                } else if settings.token != nil || settings.mappings != original {
                    settings.token = nil
                    try persist()
                }
            }
            hasToken = try readToken() != nil
        } catch { alert("Ayarlar yüklenemedi", "Ayar dosyası veya Anahtar Zinciri okunamadı. Mac ayarlarını kontrol et.") }
    }

    private func readToken() throws -> String? {
        var query = tokenQuery
        query[kSecReturnData as String] = true
        query[kSecMatchLimit as String] = kSecMatchLimitOne
        var result: CFTypeRef?
        let status = SecItemCopyMatching(query as CFDictionary, &result)
        if status == errSecItemNotFound { return nil }
        guard status == errSecSuccess, let data = result as? Data, let token = String(data: data, encoding: .utf8) else {
            throw NSError(domain: NSOSStatusErrorDomain, code: Int(status))
        }
        return token
    }

    private func storeToken(_ token: String) throws {
        let data = Data(token.utf8)
        let attributes = [kSecValueData as String: data]
        var status = SecItemUpdate(tokenQuery as CFDictionary, attributes as CFDictionary)
        if status == errSecItemNotFound {
            var item = tokenQuery
            item[kSecValueData as String] = data
            status = SecItemAdd(item as CFDictionary, nil)
        }
        guard status == errSecSuccess else { throw NSError(domain: NSOSStatusErrorDomain, code: Int(status)) }
    }

    private func editToken() {
        let prompt = NSAlert()
        prompt.messageText = "API anahtarını kaydet"
        let field = NSSecureTextField(frame: NSRect(x: 0, y: 0, width: 330, height: 24))
        field.placeholderString = "API anahtarı"
        prompt.accessoryView = field
        prompt.window.initialFirstResponder = field
        prompt.addButton(withTitle: "Kaydet")
        prompt.addButton(withTitle: "İptal")
        guard prompt.runModal() == .alertFirstButtonReturn else { return }
        let token = field.stringValue.trimmingCharacters(in: .whitespacesAndNewlines)
        guard !token.isEmpty else { sendToPage("showToast", "API anahtarı boş olamaz."); return }
        do {
            try storeToken(token)
            hasToken = true
            refreshPage()
            sendToPage("showToast", "API anahtarı Anahtar Zinciri’ne kaydedildi.")
        } catch { alert("API anahtarı kaydedilemedi", error.localizedDescription) }
    }

    private func persist() throws {
        var diskSettings = settings
        diskSettings.token = nil
        try JSONEncoder().encode(diskSettings).write(to: configURL, options: .atomic)
    }
    private func readLog() -> String {
        logLock.lock(); defer { logLock.unlock() }
        do { return try String(contentsOf: logURL, encoding: .utf8) }
        catch let error as CocoaError where error.code == .fileReadNoSuchFile { return "" }
        catch { return "Tarama günlüğü okunamadı: \(error.localizedDescription)" }
    }
    private func state() -> [String: Any] {
        let mappings = settings.mappings.map { ["label": $0.label, "folder": $0.folder, "sheet": $0.sheet, "cell": $0.cell] }
        return ["endpoint": settings.endpoint, "hasToken": hasToken, "mappings": mappings, "log": readLog(), "scanning": scanning, "nextScanAt": ISO8601DateFormatter().string(from: due)]
    }
    private func sendToPage(_ function: String, _ value: Any) {
        guard let data = try? JSONSerialization.data(withJSONObject: value, options: [.fragmentsAllowed]), let json = String(data: data, encoding: .utf8) else { return }
        webView.evaluateJavaScript("window.\(function)(\(json));", completionHandler: nil)
    }
    private func refreshPage() { sendToPage("receiveState", state()) }
    private func alert(_ title: String, _ message: String) {
        let dialog = NSAlert(); dialog.messageText = title; dialog.informativeText = message; dialog.addButton(withTitle: "Tamam"); dialog.runModal()
    }

    func userContentController(_ userContentController: WKUserContentController, didReceive message: WKScriptMessage) {
        guard message.frameInfo.isMainFrame, message.frameInfo.request.url?.isFileURL == true, let body = message.body as? [String: Any], let action = body["action"] as? String else { return }
        switch action {
        case "ready": refreshPage()
        case "saveSettings":
            let previousEndpoint = settings.endpoint
            settings.endpoint = (body["endpoint"] as? String ?? "").trimmingCharacters(in: .whitespacesAndNewlines)
            do {
                try persist()
                refreshPage()
                sendToPage("settingsSaved", true)
            } catch {
                settings.endpoint = previousEndpoint
                alert("Ayarlar kaydedilemedi", error.localizedDescription)
            }
        case "editToken": editToken()
        case "saveMapping":
            guard let m = decodeMapping(body["mapping"]) else { sendToPage("showToast", "Eşleştirme bilgileri eksik."); return }
            let index = body["index"] as? Int
            if let index, settings.mappings.indices.contains(index) { settings.mappings[index] = m } else { settings.mappings.append(m) }
            saveAndRefresh()
        case "removeMapping":
            if let index = body["index"] as? Int, settings.mappings.indices.contains(index) { settings.mappings.remove(at: index); saveAndRefresh() }
        case "reorder":
            if let list = decodeMappings(body["mappings"]) { settings.mappings = list; saveAndRefresh() }
        case "importMappings":
            guard let list = decodeMappings(body["mappings"]), !list.isEmpty else { sendToPage("showToast", "JSON dosyasında eşleştirme bulunamadı."); return }
            let converted = list.map { Mapping(label: $0.label, folder: localPathForMac($0.folder), sheet: $0.sheet, cell: $0.cell).migratingLegacyTarget() }
            let confirm = NSAlert(); confirm.messageText = "Listeyi içe aktar?"; confirm.informativeText = "\(converted.count) eşleştirme mevcut listenin yerine geçecek."; confirm.addButton(withTitle: "İçe aktar"); confirm.addButton(withTitle: "İptal")
            if confirm.runModal() == .alertFirstButtonReturn { settings.mappings = converted; saveAndRefresh() }
        case "exportMappings": exportMappings()
        case "chooseFolder": chooseFolder()
        case "scan":
            if let index = body["index"] as? Int { startScan(indices: [index]) } else { startScan(indices: Array(settings.mappings.indices)) }
        case "showLog": sendToPage("receiveLog", readLog())
        case "clearLog": clearLog()
        default: break
        }
    }
    private func decodeMapping(_ value: Any?) -> Mapping? {
        guard let d = value as? [String: Any], let label = d["label"] as? String, let folder = d["folder"] as? String, let sheet = d["sheet"] as? String, let cell = d["cell"] as? String,
              !label.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty, !folder.isEmpty, !sheet.isEmpty, cell.range(of: #"^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$"#, options: .regularExpression) != nil else { return nil }
        return Mapping(label: label, folder: folder, sheet: sheet, cell: cell.replacingOccurrences(of: "$", with: "").uppercased())
    }
    private func decodeMappings(_ value: Any?) -> [Mapping]? {
        guard let list = value as? [[String: Any]] else { return nil }
        var out: [Mapping] = []
        for item in list { guard let mapping = decodeMapping(item) else { return nil }; out.append(mapping) }
        return out
    }
    private func saveAndRefresh() {
        do { try persist(); refreshPage() } catch { alert("Liste kaydedilemedi", error.localizedDescription) }
    }
    private func localPathForMac(_ raw: String) -> String {
        let path = raw.replacingOccurrences(of: "\\", with: "/").precomposedStringWithCanonicalMapping
        let root = "C:/Users/Public/Yedek/Sunular"
        if path.lowercased().hasPrefix(root.lowercased()) {
            let suffix = String(path.dropFirst(root.count)).trimmingCharacters(in: CharacterSet(charactersIn: "/"))
            return "/Volumes/sunularr" + (suffix.isEmpty ? "" : "/" + suffix)
        }
        return path
    }
    private func chooseFolder() {
        let panel = NSOpenPanel(); panel.title = "Taranacak klasörü seç"; panel.canChooseFiles = false; panel.canChooseDirectories = true; panel.allowsMultipleSelection = false
        if panel.runModal() == .OK, let url = panel.url { sendToPage("setFolderPath", url.path) }
    }
    private func exportMappings() {
        let panel = NSSavePanel(); panel.nameFieldStringValue = "PPTX_Sayaci_Eslestirmeleri.json"
        guard panel.runModal() == .OK, let url = panel.url else { return }
        do {
            let bundle = MappingBundle(format: "PPTXSayaciMappings", version: 1, mappings: settings.mappings)
            let encoder = JSONEncoder(); encoder.outputFormatting = [.prettyPrinted, .sortedKeys]
            try encoder.encode(bundle).write(to: url, options: .atomic); sendToPage("showToast", "Liste dışa aktarıldı; API bilgileri eklenmedi.")
        } catch { alert("Liste dışa aktarılamadı", error.localizedDescription) }
    }
    private func clearLog() {
        let confirm = NSAlert(); confirm.messageText = "Tarama günlüğü temizlensin mi?"; confirm.informativeText = "Günlükteki kayıtlar silinecek."; confirm.addButton(withTitle: "Temizle"); confirm.addButton(withTitle: "İptal")
        guard confirm.runModal() == .alertFirstButtonReturn else { return }
        logLock.lock()
        let removal = Result {
            if FileManager.default.fileExists(atPath: logURL.path) { try FileManager.default.removeItem(at: logURL) }
        }
        logLock.unlock()
        do {
            try removal.get()
            refreshPage()
            sendToPage("showToast", "Tarama günlüğü temizlendi.")
        } catch { alert("Günlük temizlenemedi", error.localizedDescription) }
    }
    private func appendLog(_ lines: [String]) throws {
        logLock.lock(); defer { logLock.unlock() }
        let text = lines.joined(separator: "\n") + "\n"
        if FileManager.default.fileExists(atPath: logURL.path) {
            let handle = try FileHandle(forWritingTo: logURL)
            defer { try? handle.close() }
            try handle.seekToEnd()
            try handle.write(contentsOf: Data(text.utf8))
        } else { try Data(text.utf8).write(to: logURL, options: .atomic) }
    }
    private func startScan(indices: [Int], automatic: Bool = false) {
        func reportIssue(_ message: String) {
            scanStatus.title = message
            if !automatic { sendToPage("showToast", message) }
        }
        guard !scanning else { sendToPage("showToast", "Tarama zaten sürüyor."); return }
        let endpoint = settings.endpoint
        guard endpoint.range(of: #"^https://script\.google\.com/macros/s/[^/?#]+/exec$"#, options: .regularExpression) != nil else {
            reportIssue("Geçerli bir Apps Script /exec adresi kaydet."); return
        }
        let token: String
        do {
            guard let saved = try readToken(), !saved.isEmpty else {
                reportIssue("Önce API anahtarını kaydet."); return
            }
            token = saved
        } catch { reportIssue("Kayıtlı API anahtarı okunamadı."); return }
        let selected = indices.filter { settings.mappings.indices.contains($0) }.map { settings.mappings[$0] }
        guard !selected.isEmpty else { sendToPage("showToast", "Önce bir eşleştirme ekle."); return }
        scanning = true
        scanStatus.title = "Tarama sürüyor…"
        sendToPage("setScanning", true)
        DispatchQueue.global(qos: .userInitiated).async {
            var results: [String] = []
            var successes = 0
            for m in selected {
                let timestamp = DateFormatter.localizedString(from: Date(), dateStyle: .short, timeStyle: .medium)
                let target = "\(m.label) -> \(m.sheet)!\(m.cell)"
                var files: [String] = []
                var skipped: [String] = []
                var result: String
                do {
                    let scan = try Self.countPptx(in: URL(fileURLWithPath: m.folder))
                    try Self.send(count: scan.count, mapping: m, endpoint: endpoint, token: token)
                    result = "\(target): \(scan.count) PPTX"
                    files = scan.files
                    skipped = scan.skipped
                    successes += 1
                } catch {
                    result = "\(target): HATA: \(error.localizedDescription)"
                }
                do { try self.appendLog(["[\(timestamp)] \(result)"] + files.map { "SAYILDI: \($0)" } + skipped.map { "ATLANDI: \($0)" }) }
                catch { result += " (günlük kaydedilemedi)" }
                results.append(result)
            }
            let summary = "\(successes) başarılı, \(selected.count - successes) başarısız."
            let report: [String: Any] = ["summary": summary, "results": results]
            DispatchQueue.main.async {
                self.scanStatus.title = DateFormatter.localizedString(from: Date(), dateStyle: .none, timeStyle: .short) + " · " + summary
                self.scanning = false
                self.refreshPage()
                self.sendToPage("receiveResults", report)
            }
        }
    }
    private static func normalized(_ name: String) -> String {
        name.decomposedStringWithCanonicalMapping.unicodeScalars.filter { !CharacterSet.nonBaseCharacters.contains($0) }.map(String.init).joined().lowercased()
    }
    private static func countPptx(in root: URL) throws -> ScanResult {
        var isDirectory: ObjCBool = false
        guard FileManager.default.fileExists(atPath: root.path, isDirectory: &isDirectory), isDirectory.boolValue else { throw NSError(domain: "PPTXSayaci", code: 1, userInfo: [NSLocalizedDescriptionKey: "Klasör bulunamadı veya erişilemiyor: \(root.path)"]) }
        var files: [String] = []; var skipped: [String] = []
        func walk(_ directory: URL) throws {
            let children = try FileManager.default.contentsOfDirectory(at: directory, includingPropertiesForKeys: [.isDirectoryKey, .isSymbolicLinkKey], options: [])
            for child in children {
                let values = try child.resourceValues(forKeys: [.isDirectoryKey, .isSymbolicLinkKey])
                if values.isSymbolicLink == true { continue }
                if values.isDirectory == true {
                    let name = Self.normalized(child.lastPathComponent)
                    if name == "cekildi" || name.contains("soru") { skipped.append(child.path); continue }
                    try walk(child)
                } else if child.pathExtension.lowercased() == "pptx" && !child.lastPathComponent.hasPrefix("~$") { files.append(child.path) }
            }
        }
        try walk(root); return ScanResult(files: files.sorted(), skipped: skipped.sorted())
    }
    private static func send(count: Int, mapping: Mapping, endpoint: String, token: String) throws {
        guard let url = URL(string: endpoint) else { throw NSError(domain: "PPTXSayaci", code: 2, userInfo: [NSLocalizedDescriptionKey: "Apps Script adresi geçersiz."]) }
        var request = URLRequest(url: url, timeoutInterval: 120); request.httpMethod = "POST"; request.setValue("application/json; charset=utf-8", forHTTPHeaderField: "Content-Type")
        request.httpBody = try JSONSerialization.data(withJSONObject: ["token": token, "sheetName": mapping.sheet, "cell": mapping.cell, "count": count])
        let semaphore = DispatchSemaphore(value: 0); var result: Result<(Data, URLResponse), Error>!
        URLSession.shared.dataTask(with: request) { data, response, error in
            if let error { result = .failure(error) }
            else if let data, let response { result = .success((data, response)) }
            else { result = .failure(NSError(domain: "PPTXSayaci", code: 3, userInfo: [NSLocalizedDescriptionKey: "Sunucudan yanıt alınamadı."])) }
            semaphore.signal()
        }.resume(); semaphore.wait()
        let (data, response) = try result.get()
        guard let http = response as? HTTPURLResponse else { throw NSError(domain: "PPTXSayaci", code: 4, userInfo: [NSLocalizedDescriptionKey: "Apps Script HTTP yanıtı alınamadı."]) }
        guard (200...299).contains(http.statusCode) else { throw NSError(domain: "PPTXSayaci", code: 4, userInfo: [NSLocalizedDescriptionKey: "Apps Script HTTP \(http.statusCode). Dağıtım erişimini ve /exec adresini kontrol et."]) }
        guard let reply = try? JSONDecoder().decode(AppsScriptReply.self, from: data) else {
            throw NSError(domain: "PPTXSayaci", code: 5, userInfo: [NSLocalizedDescriptionKey: "Apps Script geçerli bir sonuç döndürmedi."])
        }
        guard reply.ok else {
            let reason = (reply.error ?? "Bilinmeyen hata").replacingOccurrences(of: token, with: "[gizli]")
            throw NSError(domain: "PPTXSayaci", code: 5, userInfo: [NSLocalizedDescriptionKey: "E-Tablo güncellemesi başarısız: \(reason)"])
        }
    }
}

let app = NSApplication.shared
let delegate = AppDelegate()
app.delegate = delegate
app.setActivationPolicy(.regular)
app.run()
