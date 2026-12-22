#if DEBUG && os(iOS)
import SwiftUI

/// Development builds only. `-OfficeIMOOpen <file>` opens Documents/<file> from the app's container straight into a
/// document window. The simulator's document browser cannot read or create files when the simulator's data lives on
/// an external volume, so this exercises the window without it; the system's document handling is unchanged.
/// `-OfficeIMOConvert <file>` shows Convert for it instead.
enum DevelopmentHarness {
    static var file: String? {
        let arguments = ProcessInfo.processInfo.arguments
        if arguments.contains("-OfficeIMOScanFromPhotos") { return "" }
        guard let index = arguments.firstIndex(where: { $0 == "-OfficeIMOOpen" || $0 == "-OfficeIMOConvert" }), index + 1 < arguments.count else { return nil }
        return arguments[index + 1]
    }

    /// `-OfficeIMOScanFromPhotos` runs the launch screen's New PDF from Photos and opens the new PDF.
    static var scansFromPhotos: Bool { ProcessInfo.processInfo.arguments.contains("-OfficeIMOScanFromPhotos") }
    static var converts: Bool { ProcessInfo.processInfo.arguments.contains("-OfficeIMOConvert") }
}

struct DevelopmentHarnessApp: App {
    private let url: URL
    private let document: StudioDocument?
    private let viewed: ViewerDocument?

    init() {
        StudioDocument.removeStaleWorkingCopies()
        let documents = FileManager.default.urls(for: .documentDirectory, in: .userDomainMask)[0]
        url = documents.appending(path: DevelopmentHarness.file ?? "")
        // Word, Excel, PowerPoint and other documents open in the viewer, as they do from the document browser.
        let isPDF = url.pathExtension.lowercased() == "pdf"
        document = isPDF && !DevelopmentHarness.converts ? try? StudioDocument(contentsOf: url) : nil
        viewed = isPDF || DevelopmentHarness.converts ? nil : try? ViewerDocument(contentsOf: url)
    }

    var body: some Scene {
        WindowGroup {
            if DevelopmentHarness.scansFromPhotos {
                HarnessScan()
            } else if DevelopmentHarness.converts {
                HarnessConvert(input: url)
            } else if let document {
                HarnessWindow(document: document, url: url)
            } else if let viewed {
                HarnessViewer(document: viewed)
            } else {
                ContentUnavailableView("No Document", systemImage: "doc", description: Text(url.lastPathComponent))
            }
        }
        .commands { StudioCommands() }
    }
}

/// Convert without the file picker, opening a PDF it makes as the start screen does.
private struct HarnessConvert: View {
    let input: URL
    @State private var converted: (StudioDocument, URL)?
    @State private var isPresented = true

    var body: some View {
        if let (document, url) = converted {
            HarnessWindow(document: document, url: url)
        } else {
            Button("Convert") { isPresented = true }
                .sheet(isPresented: $isPresented) {
                    ConvertSheet(input: input) { pdf in
                        isPresented = false
                        if let pdf, let document = try? StudioDocument(contentsOf: pdf) { converted = (document, pdf) }
                    }
                }
        }
    }
}

/// The scan flow without the document browser: photos, Vision recognition and the engine, then the new PDF.
private struct HarnessScan: View {
    @State private var scanned: (StudioDocument, URL)?
    @State private var message: String?

    var body: some View {
        if let (document, url) = scanned {
            HarnessWindow(document: document, url: url)
        } else {
            ContentUnavailableView {
                Label("New PDF from Photos", systemImage: "doc.viewfinder")
            } description: {
                Text(message ?? "Choose photos of pages to make a searchable PDF.")
            } actions: {
                Button("Choose Photos") {
                    Task {
                        do {
                            if let url = try await ScanSources.newDocumentFromPhotos() {
                                scanned = (try StudioDocument(contentsOf: url), url)
                            }
                        } catch {
                            message = error.localizedDescription
                        }
                    }
                }
                .buttonStyle(.borderedProminent)
            }
        }
    }
}

/// A viewed document, whose Edit as PDF opens the PDF here: the harness has no document browser to open it from.
private struct HarnessViewer: View {
    let document: ViewerDocument
    @State private var edited: (StudioDocument, URL)?
    @State private var message: String?

    var body: some View {
        if let (pdf, url) = edited {
            HarnessWindow(document: pdf, url: url)
        } else {
            NavigationStack {
                ViewerWindow(document: document) { url in
                    do {
                        edited = (try StudioDocument(contentsOf: url), url)
                    } catch {
                        message = error.localizedDescription
                    }
                }
                .navigationTitle(document.name)
                .alert("Couldn’t Open the PDF", isPresented: Binding { message != nil } set: { if !$0 { message = nil } }) {
                    Button("OK") {}
                } message: {
                    Text(message ?? "")
                }
            }
        }
    }
}

/// Mirrors the navigation container supplied by the normal iOS document group.
private struct HarnessWindow: View {
    let document: StudioDocument
    let url: URL
    var body: some View {
        NavigationStack {
            window.navigationBarTitleDisplayMode(.inline)
        }
    }

    private var window: some View {
        DocumentWindow(document: document, fileURL: url, title: url.deletingPathExtension().lastPathComponent)
    }
}
#endif
