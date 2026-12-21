#if os(iOS)
import SwiftUI
import UIKit
import UniformTypeIdentifiers

/// Convert on iPad and iPhone: the system document picker offers the formats the engine converts, and a sheet asks what
/// the file should become. A PDF opens as a new document; any other file is saved or shared.
@MainActor
enum ConversionSources {
    static func convert() {
        Task {
            do {
                let types = try await DocumentConversion.contentTypes()
                guard let input = await DocumentPickerSession(types: types, allowsMultiple: false).run().first else { return }
                present(input)
            } catch {
                let alert = UIAlertController(title: nil, message: error.localizedDescription, preferredStyle: .alert)
                alert.addAction(UIAlertAction(title: String(localized: "OK"), style: .default))
                _ = await ScanSources.present(alert)
            }
        }
    }

    /// Asks what a file should become. The picker's own copy is removed once the sheet closes.
    private static func present(_ input: URL) {
        // Weak, as the view's own closure refers to it.
        weak var host: UIHostingController<ConvertSheet>?
        let controller = ConvertController(rootView: ConvertSheet(input: input) { pdf in
            host?.dismiss(animated: true) { if let pdf { LaunchDocuments.open { pdf } } }
        })
        controller.temporaryInput = input
        host = controller
        Task { _ = await ScanSources.present(controller) }
    }

    /// One new PDF from the files the user picks, for Combine Files.
    static func newDocumentFromFiles() async throws -> URL? {
        let inputs = await DocumentPickerSession(types: PageSources.contentTypes, allowsMultiple: true).run()
        guard !inputs.isEmpty, let ordered = await chooseOrder(CombineOrderView.sorted(inputs)) else { return nil }
        let output = try await DocumentConversion.combine(ordered)
        StudioTemporaryFiles.markReturnedOutput(output)
        return output
    }

    private static func chooseOrder(_ files: [URL]) async -> [URL]? {
        await withCheckedContinuation { continuation in
            var host: UIHostingController<CombineOrderView>?
            let view = CombineOrderView(files: files) { result in
                guard let current = host else { return }
                host = nil
                current.dismiss(animated: true) { continuation.resume(returning: result) }
            }
            let controller = UIHostingController(rootView: view)
            controller.isModalInPresentation = true
            host = controller
            Task {
                if !(await ScanSources.present(controller)), host != nil {
                    host = nil
                    continuation.resume(returning: nil)
                }
            }
        }
    }
}

/// Holds the Convert sheet, and removes the picker's copy of the file when the sheet is dismissed.
private final class ConvertController: UIHostingController<ConvertSheet> {
    var temporaryInput: URL?

    override func viewDidDisappear(_ animated: Bool) {
        super.viewDidDisappear(animated)
        guard isBeingDismissed, let temporaryInput else { return }
        try? FileManager.default.removeItem(at: temporaryInput)
    }
}

/// The system document picker. It hands over a copy the app owns, unless the file is to be opened in place.
@MainActor
final class DocumentPickerSession: NSObject, UIDocumentPickerDelegate {
    private let types: [UTType]
    private let allowsMultiple: Bool
    private let asCopy: Bool
    private var continuation: CheckedContinuation<[URL], Never>?
    private var keepAlive: DocumentPickerSession?

    init(types: [UTType], allowsMultiple: Bool, asCopy: Bool = true) {
        self.types = types
        self.allowsMultiple = allowsMultiple
        self.asCopy = asCopy
    }

    func run() async -> [URL] {
        await withCheckedContinuation { continuation in
            self.continuation = continuation
            let picker = UIDocumentPickerViewController(forOpeningContentTypes: types, asCopy: asCopy)
            picker.delegate = self
            picker.allowsMultipleSelection = allowsMultiple
            keepAlive = self
            Task { if !(await ScanSources.present(picker)) { self.finish([]) } }
        }
    }

    func documentPicker(_ controller: UIDocumentPickerViewController, didPickDocumentsAt urls: [URL]) {
        finish(urls)
    }

    func documentPickerWasCancelled(_ controller: UIDocumentPickerViewController) {
        finish([])
    }

    private func finish(_ urls: [URL]) {
        continuation?.resume(returning: urls)
        continuation = nil
        keepAlive = nil
    }
}
#endif
