import PDFKit
import SwiftUI

/// The window of a viewed Word, Excel, PowerPoint or other document: its pages as converted to PDF, read-only, with
/// Edit as PDF to work on them in a PDF window and Save as PDF to keep a copy.
struct ViewerWindow: View {
    @State private var model: ViewerModel
    @State private var isExporting = false
    @State private var exportError: String?
    @State private var place = ViewerPlace()
    private let fileURL: URL?
    @Environment(\.dismiss) private var dismiss
    #if os(macOS)
    @Environment(\.newDocument) private var newDocument
    #else
    /// Opens the converted PDF's copy. Without one, the PDF opens from the document browser.
    private let openPDF: ((URL) -> Void)?
    #endif

    #if os(macOS)
    init(document: ViewerDocument, fileURL: URL? = nil) {
        self.fileURL = fileURL
        _model = State(initialValue: ViewerModel(document: document))
    }
    #else
    init(document: ViewerDocument, fileURL: URL? = nil, openPDF: ((URL) -> Void)? = nil) {
        self.fileURL = fileURL
        _model = State(initialValue: ViewerModel(document: document))
        self.openPDF = openPDF
    }
    #endif

    var body: some View {
        content
            .frame(maxWidth: .infinity, maxHeight: .infinity)
            .task {
                #if os(iOS)
                // A long conversion shows its progress.
                DocumentHandover.end(after: .seconds(1.5))
                #endif
                await model.load()
                #if os(iOS)
                DocumentHandover.end()
                #endif
            }
            .onDisappear {
                place.keep(for: fileURL)
                model.close()
                #if os(iOS)
                LaunchDocuments.documentClosed(fileURL)
                #endif
            }
            .toolbar {
                ToolbarItemGroup(placement: .primaryAction) {
                    Group {
                        Button("Edit as PDF", systemImage: "pencil.and.outline", action: editAsPDF)
                        Button("Save as PDF…", systemImage: "square.and.arrow.down") { isExporting = true }
                    }
                    .disabled(model.pdf == nil)
                }
            }
            .fileExporter(isPresented: $isExporting, document: model.pdf.map(ConvertedPDF.init), contentType: .pdf,
                          defaultFilename: model.pdfName) { result in
                if case .failure(let error) = result, (error as? CocoaError)?.code != .userCancelled {
                    exportError = error.localizedDescription
                }
            }
            .alert("Couldn’t Save the PDF", isPresented: Binding { exportError != nil } set: { if !$0 { exportError = nil } }) {
                Button("OK") {}
            } message: {
                Text(exportError ?? "")
            }
            #if os(macOS)
            .frame(minWidth: 480, minHeight: 360)
            #else
            .background { BackToReading(isActive: false) {} willClose: { LaunchDocuments.documentWillClose(fileURL) } }
            #endif
    }

    @ViewBuilder private var content: some View {
        switch model.phase {
        case .converting:
            ProgressView("Preparing “\(model.document.name)”…")
        case .failed(let message):
            ContentUnavailableView {
                Label("Can’t Show This Document", systemImage: "doc.questionmark")
            } description: {
                Text(message)
            }
        case .ready(let pages, _, let differs):
            ConvertedPagesView(document: pages, start: ReadingPlaces.place(for: fileURL), place: place)
                .accessibilityIdentifier(StudioAccessibilityID.viewerPages)
                .ignoresSafeArea(edges: .bottom)
                .safeAreaInset(edge: .bottom) {
                    Text(differs ? "A PDF copy. Some content looks different from the original." : "A PDF copy of the original.")
                    .font(.footnote)
                    .lineLimit(2)
                    .foregroundStyle(.secondary)
                    .multilineTextAlignment(.center)
                    .padding(.horizontal)
                    .padding(.vertical, 8)
                    .frame(maxWidth: .infinity)
                    .background(.bar)
                }
        }
    }

    private func editAsPDF() {
        guard let pdf = model.pdf else { return }
        #if os(macOS)
        do {
            let document = try StudioDocument(contentsOf: pdf)
            newDocument { document }
        } catch {
            exportError = error.localizedDescription
        }
        #else
        // The PDF opens from the document browser once this window has closed, as the launch screen's Convert does,
        // so the browser never shows this document's title over the PDF.
        let copy = StudioTemporaryFiles.root.appending(path: "Converted/\(UUID().uuidString)", directoryHint: .isDirectory)
            .appending(path: pdf.lastPathComponent)
        do {
            try FileManager.default.createDirectory(at: copy.deletingLastPathComponent(), withIntermediateDirectories: true)
            try FileManager.default.copyItem(at: pdf, to: copy)
        } catch {
            exportError = error.localizedDescription
            return
        }
        if let openPDF {
            openPDF(copy)
            return
        }
        DocumentHandover.begin()
        LaunchDocuments.endActivity(of: fileURL)
        dismiss()
        LaunchDocuments.open(from: fileURL, at: place.current) { copy }
        #endif
    }
}

/// The part of the converted pages in view, for continuing there later.
@MainActor
final class ViewerPlace {
    private weak var view: PDFView?
    private var last: ReadingPlace?
    /// Until the view is at the place it starts from, its own place is not the reader's.
    private var isRestoring = false

    func follow(_ view: PDFView, from start: ReadingPlace?) {
        self.view = view
        (view as? ConvertedPDFView)?.willLeave = { [weak self] in _ = self?.current }
        guard let start, start.page > 1 || start.y > 0.01 || abs(start.zoom - 1) > 0.02 else { return }
        last = start
        isRestoring = true
        // The PDF view goes to a place only once it has laid its pages out, so it stays hidden rather than jump there.
        show(view, false)
        Task { [weak view] in
            #if os(macOS)
            let enough = 1
            #else
            // The room under the bars changes while the document opens, so the place must hold for a moment.
            let enough = 3
            #endif
            var settled = 0
            for _ in 0..<40 {
                guard let view else { break }
                settled = go(to: start, in: view) ? settled + 1 : 0
                if settled == enough { break }
                try? await Task.sleep(for: .milliseconds(25))
            }
            isRestoring = false
            if let view { show(view, true) }
        }
    }

    private func show(_ view: PDFView, _ isShown: Bool) {
        #if os(macOS)
        view.alphaValue = isShown ? 1 : 0
        #else
        view.alpha = isShown ? 1 : 0
        #endif
    }

    /// Whether the view is at the place.
    private func go(to start: ReadingPlace, in view: PDFView) -> Bool {
        guard let page = view.document?.page(at: start.page - 1) else { return true }
        guard view.window != nil, !view.bounds.isEmpty else { return false }
        view.layoutDocumentView()
        #if os(macOS)
        let before = view.currentDestination
        #endif
        let box = page.bounds(for: .cropBox)
        // A zoom that was chosen, rather than the width of the window.
        if abs(start.zoom - 1) > 0.02, view.scaleFactorForSizeToFit > 0 {
            view.autoScales = false
            view.scaleFactor = min(max(view.scaleFactorForSizeToFit * start.zoom, view.minScaleFactor), view.maxScaleFactor)
        }
        let middle = CGPoint(x: box.midX + start.x * box.width, y: box.maxY - max(start.y, 0) * box.height)
        #if os(macOS)
        view.go(to: PDFDestination(page: page, at: CGPoint(x: middle.x - visibleWidth(of: view) / 2, y: middle.y)))
        guard let before, let after = view.currentDestination else { return false }
        return after.page !== before.page || hypot(after.point.x - before.point.x, after.point.y - before.point.y) > 1
        #else
        // A destination leaves the view beside the place, which would add up each time the document is opened.
        guard let scroll = view.subviews.lazy.compactMap({ $0 as? UIScrollView }).first else { return true }
        let now = view.convert(middle, from: page)
        let inset = scroll.adjustedContentInset, before = scroll.contentOffset
        let end = CGPoint(x: max(scroll.contentSize.width + inset.right - scroll.bounds.width, -inset.left),
                          y: max(scroll.contentSize.height + inset.bottom - scroll.bounds.height, -inset.top))
        let offset = CGPoint(x: min(max(before.x + now.x - view.bounds.midX, -inset.left), end.x),
                             y: min(max(before.y + now.y - view.bounds.minY, -inset.top), end.y))
        guard hypot(offset.x - before.x, offset.y - before.y) > 1 else { return true }
        scroll.setContentOffset(offset, animated: false)
        return false
        #endif
    }

    /// The page and the point on it at the top middle of the view.
    private func top(of view: PDFView) -> (page: PDFPage, point: CGPoint)? {
        #if os(macOS)
        guard let destination = view.currentDestination, let page = destination.page else { return nil }
        return (page, CGPoint(x: destination.point.x + visibleWidth(of: view) / 2, y: destination.point.y))
        #else
        // On iOS the current destination is further down than the top of the view, even on another page.
        let top = CGPoint(x: view.bounds.midX, y: view.bounds.minY)
        return view.page(for: top, nearest: true).map { ($0, view.convert(top, to: $0)) }
        #endif
    }

    private func visibleWidth(of view: PDFView) -> CGFloat { view.bounds.width / max(view.scaleFactor, 0.01) }

    var current: ReadingPlace? {
        guard !isRestoring, let view, view.window != nil, let document = view.document, let (page, point) = top(of: view) else { return last }
        let box = page.bounds(for: .cropBox)
        let fit = view.scaleFactorForSizeToFit
        var place = ReadingPlace(page: document.index(for: page) + 1, zoom: fit > 0 ? view.scaleFactor / fit : 1)
        place.y = min(max((box.maxY - point.y) / max(box.height, 1), 0), 1)
        place.x = (point.x - box.midX) / max(box.width, 1)
        last = place
        return place
    }

    func keep(for url: URL?) {
        if let current { ReadingPlaces.keep(current, for: url) }
    }
}

/// Tells when it is about to leave its window, the last moment its place can be read.
private final class ConvertedPDFView: PDFView {
    var willLeave: (() -> Void)?

    #if os(macOS)
    override func viewWillMove(toWindow window: NSWindow?) {
        if window == nil { willLeave?() }
        super.viewWillMove(toWindow: window)
    }
    #else
    override func willMove(toWindow window: UIWindow?) {
        if window == nil { willLeave?() }
        super.willMove(toWindow: window)
    }
    #endif
}

/// The converted pages in the system's PDF view: scrolling, zooming and text selection, nothing that edits.
#if os(macOS)
private struct ConvertedPagesView: NSViewRepresentable {
    let document: PDFDocument
    let start: ReadingPlace?
    let place: ViewerPlace

    func makeNSView(context: Context) -> PDFView {
        let view = ConvertedPDFView()
        configure(view)
        place.follow(view, from: start)
        return view
    }

    func updateNSView(_ view: PDFView, context: Context) {
        if view.document !== document { view.document = document }
    }

    private func configure(_ view: PDFView) {
        view.autoScales = true
        view.displayMode = .singlePageContinuous
        view.displaysPageBreaks = true
        view.document = document
    }
}
#else
private struct ConvertedPagesView: UIViewRepresentable {
    let document: PDFDocument
    let start: ReadingPlace?
    let place: ViewerPlace

    func makeUIView(context: Context) -> PDFView {
        let view = ConvertedPDFView()
        view.autoScales = true
        view.displayMode = .singlePageContinuous
        view.displaysPageBreaks = true
        view.document = document
        place.follow(view, from: start)
        return view
    }

    func updateUIView(_ view: PDFView, context: Context) {
        if view.document !== document { view.document = document }
    }
}
#endif
