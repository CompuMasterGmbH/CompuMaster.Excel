import AppKit
import CoreServices
import Darwin
import Foundation
import UniformTypeIdentifiers

@main
enum RegisterWorkbookFileTypes {
    @MainActor
    static func main() async {
        var arguments = Array(CommandLine.arguments.dropFirst())
        let checkOnly = arguments.first == "--check"
        if checkOnly {
            arguments.removeFirst()
        }
        guard arguments.count >= 2, arguments[0].hasPrefix("/") else {
            fail("Usage: RegisterWorkbookFileTypes [--check] <absolute .app path> <UTI> [<UTI> ...]", status: 2)
        }

        let application = URL(fileURLWithPath: arguments[0], isDirectory: true)
            .standardizedFileURL.resolvingSymlinksInPath()
        guard application.pathExtension.lowercased() == "app",
              let bundle = Bundle(url: application),
              bundle.object(forInfoDictionaryKey: "CFBundlePackageType") as? String == "APPL",
              bundle.bundleIdentifier != nil,
              let executable = bundle.executableURL,
              FileManager.default.isExecutableFile(atPath: executable.path) else {
            fail("The path does not identify a valid macOS application bundle: \(application.path)", status: 2)
        }

        let declarations = bundle.infoDictionary?["CFBundleDocumentTypes"] as? [[String: Any]] ?? []
        let supportedTypes = Set(declarations.flatMap { $0["LSItemContentTypes"] as? [String] ?? [] })
        let identifiers = arguments.dropFirst()
        let unsupported = identifiers.filter { !supportedTypes.contains($0) }
        guard unsupported.isEmpty else {
            fail("The bundle does not declare support for: \(unsupported.joined(separator: ", "))", status: 2)
        }
        if checkOnly {
            print("Validated \(identifiers.count) file type declarations in \(application.lastPathComponent).")
            return
        }

        DispatchQueue.global().asyncAfter(deadline: .now() + .seconds(120)) {
            fail("Timed out while waiting for macOS to finish registering the default application.", status: 124)
        }

        // A direct invocation of an uninstalled bundle may precede its first Finder launch.
        let registration = LSRegisterURL(application as CFURL, false)
        guard registration == noErr else {
            fail("Launch Services could not register the application bundle (OSStatus \(registration)).")
        }

        var failed = false
        let workspace = NSWorkspace.shared
        for identifier in identifiers {
            guard let type = UTType(identifier) else {
                writeError("macOS does not recognize the declared content type \(identifier).")
                failed = true
                continue
            }

            let wasDefault = isDefault(workspace, application: application, for: type)
            do {
                // The effective default can be a Launch Services fallback without a saved user choice.
                try await workspace.setDefaultApplication(at: application, toOpen: type)
                if isDefault(workspace, application: application, for: type) {
                    let result = wasDefault ? "already the default application." : "default application registered."
                    print("\(identifier): \(result)")
                } else {
                    writeError("\(identifier): macOS did not report this bundle as the default after registration.")
                    failed = true
                }
            } catch {
                writeError("\(identifier): \(error.localizedDescription)")
                failed = true
            }
        }

        if failed {
            exit(1)
        }
    }

    @MainActor
    private static func isDefault(_ workspace: NSWorkspace, application: URL, for type: UTType) -> Bool {
        workspace.urlForApplication(toOpen: type)?.standardizedFileURL.resolvingSymlinksInPath().path == application.path
    }

    private static func writeError(_ message: String) {
        FileHandle.standardError.write(Data((message + "\n").utf8))
    }

    private static func fail(_ message: String, status: Int32 = 1) -> Never {
        writeError(message)
        exit(status)
    }
}
