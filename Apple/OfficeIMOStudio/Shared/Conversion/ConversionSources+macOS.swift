#if os(macOS)
import AppKit
import SwiftUI

/// File > Convert on the Mac: an open panel offers the formats the engine converts, and a sheet asks what the file should
/// become. A PDF opens as a new untitled document, as Preview opens the PDFs it makes; any other file is saved or shared.
@MainActor
enum ConversionSources {
    static func convert(_ newDocument: NewDocumentAction) {
        Task {
            do {
                let formats = try await Engine.conversionSources()
                let panel = NSOpenPanel()
                panel.allowedContentTypes = try await DocumentConversion.contentTypes()
                let filter = ConvertibleFilter(formats)
                panel.delegate = filter
                panel.message = String(localized: "Choose a document to convert.")
                panel.prompt = String(localized: "Choose")
                let response = await panel.begin()
                withExtendedLifetime(filter) {}
                guard response == .OK, let input = panel.url else { return }
                convert(input, newDocument)
            } catch {
                NSAlert(error: error).runModal()
            }
        }
    }

    /// Asks what a file should become.
    static func convert(_ input: URL, _ newDocument: NewDocumentAction) {
        presentSheet(title: String(localized: "Convert")) { close in
            ConvertSheet(input: input) { pdf in
                close()
                if let pdf { open(newDocument) { pdf } }
            }
        }
    }

    /// File > Combine Files on the Mac: one new PDF from several files, opened as an untitled document.
    static func newDocumentFromFiles(_ newDocument: NewDocumentAction) {
        let panel = NSOpenPanel()
        panel.allowedContentTypes = PageSources.contentTypes
        panel.allowsMultipleSelection = true
        panel.message = String(localized: "Choose the files to combine into one PDF.")
        panel.prompt = String(localized: "Combine")
        guard panel.runModal() == .OK else { return }
        let files = CombineOrderView.sorted(panel.urls)
        Task {
            guard let ordered = await chooseOrder(files) else { return }
            open(newDocument) { try await DocumentConversion.combine(ordered) }
        }
    }

    private static func chooseOrder(_ files: [URL]) async -> [URL]? {
        await withCheckedContinuation { continuation in
            presentSheet(title: String(localized: "Combine Files")) { close in
                CombineOrderView(files: files) { result in
                    close()
                    continuation.resume(returning: result)
                }
            }
        }
    }

    /// Shows a view as a sheet over the window the command came from, or as a window of its own when none is open.
    private static func presentSheet<Content: View>(title: String, @ViewBuilder content: (@escaping @MainActor () -> Void) -> Content) {
        let parent = NSApp.keyWindow ?? NSApp.mainWindow ?? NSApp.windows.first(where: \.isVisible)
        var shown: NSWindow?
        let window = NSWindow(contentViewController: NSHostingController(rootView: content {
            guard let sheet = shown else { return }
            shown = nil
            if let parent { parent.endSheet(sheet) } else { sheet.close() }
        }))
        window.title = title
        window.styleMask = [.titled]
        window.isReleasedWhenClosed = false
        shown = window
        if let parent {
            parent.beginSheet(window)
        } else {
            window.center()
            window.makeKeyAndOrderFront(nil)
        }
    }

    private static func open(_ newDocument: NewDocumentAction, _ prepare: @escaping @MainActor () async throws -> URL) {
        Task {
            do {
                let output = try await prepare()
                defer { StudioTemporaryFiles.removeGeneratedPDF(output) }
                let document = try StudioDocument(contentsOf: output)
                newDocument { document }
            } catch {
                NSAlert(error: error).runModal()
            }
        }
    }
}

/// Enables only files whose name the engine converts, and folders to browse. The panel's types also admit formats that
/// conform to them, such as any text file.
private final class ConvertibleFilter: NSObject, NSOpenSavePanelDelegate {
    private let formats: ConversionSourceList

    init(_ formats: ConversionSourceList) {
        self.formats = formats
    }

    func panel(_ sender: Any, shouldEnable url: URL) -> Bool {
        url.hasDirectoryPath || formats.source(forFileNamed: url.lastPathComponent) != nil
    }
}
#endif
