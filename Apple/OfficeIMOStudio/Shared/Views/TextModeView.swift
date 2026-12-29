import ImageIO
import SwiftUI

/// Text Mode: the document's text set for the screen instead of the page, in the reader's text size. It starts at the
/// page in view and leaves the pages at the one reached.
struct TextModeView: View {
    let session: DocumentSession
    @State private var text: ReadingText?
    @State private var failure: String?
    @State private var top: Int?
    @AppStorage("ReadingTextScale") private var scale = 1.0
    @Environment(\.colorScheme) private var colorScheme
    @ScaledMetric(relativeTo: .body) private var bodySize = 18.0

    var body: some View {
        content
            .frame(maxWidth: .infinity, maxHeight: .infinity)
            .background(paper, ignoresSafeAreaEdges: .all)
            .environment(\.colorScheme, session.darkPages ? .dark : colorScheme)
            .task(id: session.revision) {
                failure = nil
                do {
                    let read = try await session.readText()
                    top = read.firstPart(onPage: session.currentPage)?.id
                    text = read
                } catch is CancellationError {
                } catch {
                    // The text of an earlier revision is out of date.
                    text = nil
                    failure = error.localizedDescription
                }
            }
            .onChange(of: top) { _, part in
                guard let part, let page = text?.parts.first(where: { $0.id == part })?.page, page != session.currentPage else { return }
                session.currentPage = page
                session.readingPlace = ReadingPlace(page: page, zoom: session.zoomToFit)
            }
            .onChange(of: session.canvasRequest) { _, request in
                guard let request else { return }
                session.handledCanvasRequest = request.id
                switch request.kind {
                case .showPage(let page):
                    // Chosen in the page list, the outline or a menu.
                    session.readingPlace = ReadingPlace(page: page, zoom: session.zoomToFit)
                    top = text?.firstPart(onPage: page)?.id
                case .zoomIn: scale = Self.larger(scale)
                case .zoomOut: scale = Self.smaller(scale)
                case .actualSize, .fitWidth: scale = 1
                case .reveal: session.handledCanvasRequest = nil
                }
            }
    }

    static let scales = 0.6...2.5
    static func larger(_ scale: Double) -> Double { min(scale * 1.15, scales.upperBound) }
    static func smaller(_ scale: Double) -> Double { max(scale / 1.15, scales.lowerBound) }

    private var paper: Color {
        if session.darkPages { return Color(cgColor: DarkPage.paper) }
        #if os(iOS)
        return Color(uiColor: .systemBackground)
        #else
        return Color(nsColor: .textBackgroundColor)
        #endif
    }

    @ViewBuilder private var content: some View {
        if let text, text.hasText {
            ScrollView {
                LazyVStack(alignment: .leading, spacing: size * 0.8) {
                    ForEach(text.parts) { part in
                        ReadingPart(part: part, size: size) {
                            session.isTextMode = false
                            session.show(page: part.page)
                        }
                    }
                }
                .scrollTargetLayout()
                .frame(maxWidth: 680, alignment: .leading)
                .padding(.horizontal, 20)
                .padding(.vertical, 16)
                .frame(maxWidth: .infinity)
            }
            .scrollPosition(id: $top, anchor: .top)
            #if os(iOS)
            .contentShape(.rect)
            .onTapGesture { session.toggleFullScreen() }
            #endif
        } else if text != nil {
            ContentUnavailableView {
                Label("No Text to Show", systemImage: "text.page.slash")
            } description: {
                Text("The pages are pictures. Make Searchable in Tools recognizes their text.")
            } actions: {
                Button("Show Pages") { session.isTextMode = false }
            }
        } else if let failure {
            ContentUnavailableView {
                Label("No Text to Show", systemImage: "text.page.slash")
            } description: {
                Text(failure)
            } actions: {
                Button("Show Pages") { session.isTextMode = false }
            }
        } else {
            ProgressView()
        }
    }

    private var size: Double { bodySize * scale }
}

/// One heading, paragraph, list item, table or picture.
private struct ReadingPart: View {
    let part: ReadingText.Part
    let size: Double
    let showPage: () -> Void

    var body: some View {
        switch part.content {
        case .heading(let level, let text):
            Text(text)
                .font(.system(size: size * [1.7, 1.45, 1.25][min(max(level, 1), 3) - 1], weight: .bold))
                .padding(.top, size * 0.5)
                .accessibilityAddTraits(.isHeader)
                .textSelection(.enabled)
        case .paragraph(let text):
            Text(text)
                .font(.system(size: size))
                .lineSpacing(size * 0.3)
                .textSelection(.enabled)
        case .footnote(let text):
            Text(text)
                .font(.system(size: size * 0.8))
                .foregroundStyle(.secondary)
                .textSelection(.enabled)
        case .item(let marker, let level, let text):
            HStack(alignment: .firstTextBaseline, spacing: size * 0.5) {
                Text(verbatim: marker).foregroundStyle(.secondary)
                Text(text).lineSpacing(size * 0.3).textSelection(.enabled)
            }
            .font(.system(size: size))
            .padding(.leading, Double(level) * size * 1.2)
            .accessibilityElement(children: .combine)
        case .table(let rows):
            ScrollView(.horizontal) {
                Grid(alignment: .topLeading, horizontalSpacing: size, verticalSpacing: size * 0.5) {
                    ForEach(Array(rows.enumerated()), id: \.offset) { index, row in
                        GridRow {
                            ForEach(Array(row.enumerated()), id: \.offset) { _, cell in
                                Text(verbatim: cell)
                                    .fontWeight(index == 0 ? .semibold : .regular)
                                    .frame(maxWidth: size * 14, alignment: .leading)
                                    .fixedSize(horizontal: false, vertical: true)
                            }
                        }
                        if index < rows.count - 1 { Divider() }
                    }
                }
                .font(.system(size: size * 0.9))
                .padding(size * 0.6)
            }
            .background(.quaternary.opacity(0.5), in: .rect(cornerRadius: 10))
        case .picture(let url, let pixels, let description):
            ReadingPicture(url: url, pixels: pixels)
                .accessibilityLabel(description.map { Text(verbatim: $0) } ?? Text("Picture"))
        case .noText:
            pageNote("Page \(part.page) is a picture without text.")
        case .missingPicture:
            pageNote("Page \(part.page) has a picture that can’t be shown here.")
        }
    }

    private func pageNote(_ text: LocalizedStringKey) -> some View {
        HStack {
            Label(text, systemImage: "photo").foregroundStyle(.secondary)
            Spacer()
            Button("Show Page", action: showPage)
        }
        .font(.callout)
    }
}

/// A picture no larger than it is on file, read at the size it is shown.
private struct ReadingPicture: View {
    let url: URL
    let pixels: CGSize
    @State private var image: CGImage?

    var body: some View {
        Color.clear
            .aspectRatio(pixels, contentMode: .fit)
            .frame(maxWidth: min(pixels.width, 680), maxHeight: 520)
            .overlay {
                if let image { Image(decorative: image, scale: 1).resizable().scaledToFit() }
            }
            .frame(maxWidth: .infinity)
            .accessibilityElement()
            .accessibilityAddTraits(.isImage)
            .task(id: url) {
                let url = url
                image = await Task.detached {
                    let options = [kCGImageSourceCreateThumbnailFromImageAlways: true, kCGImageSourceCreateThumbnailWithTransform: true,
                                   kCGImageSourceThumbnailMaxPixelSize: 1600] as CFDictionary
                    return CGImageSourceCreateWithURL(url as CFURL, nil).flatMap { CGImageSourceCreateThumbnailAtIndex($0, 0, options) }
                }.value
            }
    }
}
