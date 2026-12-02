import AppKit
import EventKit
import Foundation

// launchd starts both the reader and its socket workers with this app's
// identity so their macOS privacy grants belong to the Outlook MCP host.
func runWorker(_ arguments: [String]) throws -> Int32 {
    guard let node = Bundle.main.object(forInfoDictionaryKey: "OutlookNodePath") as? String,
          let cli = Bundle.main.object(forInfoDictionaryKey: "OutlookCLIPath") as? String else {
        throw NSError(domain: "OutlookHost", code: 78)
    }
    let worker = Process()
    worker.executableURL = URL(fileURLWithPath: node)
    worker.arguments = [cli] + arguments
    worker.standardInput = FileHandle.standardInput
    worker.standardOutput = FileHandle.standardOutput
    worker.standardError = FileHandle.standardError
    try worker.run()
    let signals = [SIGINT, SIGTERM].map { number in
        signal(number, SIG_IGN)
        let source = DispatchSource.makeSignalSource(signal: number, queue: .global())
        source.setEventHandler { if worker.isRunning { kill(worker.processIdentifier, number) } }
        source.resume()
        return source
    }
    return withExtendedLifetime(signals) {
        worker.waitUntilExit()
        return worker.terminationStatus
    }
}

switch Array(CommandLine.arguments.dropFirst()) {
case ["reader"], ["session"]:
    let args = CommandLine.arguments[1] == "reader" ? ["serve"] : ["mcp", "--profile", "search", "--require-running"]
    do { exit(try runWorker(args)) }
    catch { FileHandle.standardError.write(Data("Cannot start Outlook MCP worker: \(error)\n".utf8)); exit(1) }
case ["authorize-calendar"]:
    if #available(macOS 14, *) {
        let app = NSApplication.shared
        app.setActivationPolicy(.accessory)
        let store = EKEventStore()
        store.requestFullAccessToEvents { granted, _ in
            withExtendedLifetime(store) { exit(granted ? 0 : 1) }
        }
        app.run()
    } else { exit(1) }
default:
    exit(64)
}
