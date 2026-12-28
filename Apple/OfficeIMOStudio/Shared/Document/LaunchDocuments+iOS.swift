#if os(iOS)
import UIKit
import UniformTypeIdentifiers

/// Starting the start screen's tools. A NewDocumentButton makes a default document without running its prepare action on
/// iOS 27, so a tool that makes a PDF keeps it with the app's documents and opens it through the document browser, as if
/// the user had picked it there.
@MainActor
enum LaunchDocuments {
    /// What the next document window tells the user about the file it opens.
    static var pendingNotice: String?

    static func start(_ tool: StudioTool) {
        switch tool {
        case .convert: ConversionSources.convert()
        case .combine: open { try await ConversionSources.newDocumentFromFiles() }
        case .scan: open { try await ScanSources.newDocumentFromCamera() }
        case .images: open { try await ScanSources.newDocumentFromPhotos() }
        case .blank: open { try ScanSources.newBlankDocument() }
        case .sample: open { SampleDocument.url }
        case .templates: TemplateLibrary.present()
        case .projectSchedules: ProjectWorkbench.present()
        case .cleanForSharing: ShareCleaner.present()
        default: openFromFiles(for: tool)
        }
    }

    /// Opens a file the user picks where it is, with a tool for a PDF when one is given.
    static func openFromFiles(for tool: StudioTool? = nil) {
        Task {
            let types = tool == nil ? [.pdf] + ViewerFormats.identifiers.map { UTType(importedAs: $0) } : [UTType.pdf]
            guard let url = await DocumentPickerSession(types: types, allowsMultiple: false, asCopy: false).run().first,
                  let browser = await uncoveredBrowser() ?? documentBrowser() else { return }
            if let tool { ToolRequest.shared.set(tool, for: url) } else { ToolRequest.shared.cancel(for: url) }
            browser.delegate?.documentBrowser?(browser, didPickDocumentsAt: [url])
        }
    }

    static func open(_ prepare: @escaping @MainActor () async throws -> URL?) {
        Task {
            do {
                guard let output = try await prepare() else { return }
                defer { StudioTemporaryFiles.removeGeneratedPDF(output) }
                let uncovered = await uncoveredBrowser()
                guard uncovered != nil || documentBrowser() != nil else { throw CocoaError(.featureUnsupported) }
                let kept = try keep(output)
                let saved = String(localized: "Saved to OfficeIMO Studio in Files.")
                // Still covered after the wait: the PDF stays in Files rather than opening under another window.
                guard let browser = uncovered else {
                    let alert = UIAlertController(title: nil, message: saved, preferredStyle: .alert)
                    alert.addAction(UIAlertAction(title: String(localized: "OK"), style: .default))
                    _ = await ScanSources.present(alert)
                    return
                }
                if output != SampleDocument.url { pendingNotice = saved }
                browser.delegate?.documentBrowser?(browser, didPickDocumentsAt: [kept])
            } catch {
                let alert = UIAlertController(title: nil, message: error.localizedDescription, preferredStyle: .alert)
                alert.addAction(UIAlertAction(title: String(localized: "OK"), style: .default))
                _ = await ScanSources.present(alert)
            }
        }
    }

    /// The document browser once nothing covers it. A picker, or a document window that is closing, such as a viewed
    /// document's after Edit as PDF, must be gone before the browser opens the next document: iOS otherwise closes the
    /// next document along with the last one and shows the last one again.
    private static func uncoveredBrowser() async -> UIDocumentBrowserViewController? {
        // The last document leaves the screen a moment before iOS has finished closing it.
        var settled = 0
        for _ in 0..<60 {
            if let browser = documentBrowser(), !isCovered(browser) {
                settled += 1
                if settled > 5 { return browser }
            } else {
                settled = 0
            }
            try? await Task.sleep(for: .milliseconds(100))
        }
        return nil
    }

    /// Whether a presented controller or an open document hides the browser. The system's document controller holds the
    /// launch screen, which presents the browser, and shows an open document beside that launch screen.
    private static func isCovered(_ browser: UIDocumentBrowserViewController) -> Bool {
        guard browser.viewIfLoaded?.window != nil else { return true }
        var path: [UIViewController] = [browser]
        while let last = path.last, let next = last.parent ?? last.presentingViewController { path.append(next) }
        return path.contains { controller in
            if let presented = controller.presentedViewController, !path.contains(presented) { return true }
            guard controller is UIDocumentViewController else { return false }
            return controller.children.contains { !path.contains($0) }
        }
    }

    /// A copy in the app's Documents folder, under a name not yet taken there.
    private static func keep(_ output: URL) throws -> URL {
        let folder = URL.documentsDirectory
        let name = output.deletingPathExtension().lastPathComponent
        var kept = folder.appending(path: output.lastPathComponent)
        // The sample is one document, however often it is opened.
        if output == SampleDocument.url, FileManager.default.fileExists(atPath: kept.path) { return kept }
        var number = 2
        while FileManager.default.fileExists(atPath: kept.path) {
            kept = folder.appending(path: "\(name) \(number).pdf")
            number += 1
        }
        try FileManager.default.copyItem(at: output, to: kept)
        return kept
    }

    /// The start screen's browser, not the one inside a document picker that is still on screen.
    private static func documentBrowser() -> UIDocumentBrowserViewController? {
        let roots = UIApplication.shared.connectedScenes.compactMap { $0 as? UIWindowScene }.flatMap(\.windows).compactMap(\.rootViewController)
        var pending = roots
        while let controller = pending.popLast() {
            if controller is UIDocumentPickerViewController { continue }
            if let browser = controller as? UIDocumentBrowserViewController { return browser }
            pending += controller.children
            if let presented = controller.presentedViewController { pending.append(presented) }
        }
        return nil
    }
}
#endif
