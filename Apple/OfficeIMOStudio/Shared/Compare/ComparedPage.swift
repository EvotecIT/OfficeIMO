import SwiftUI

/// A page of one compared document, with its differences marked, scrolled to the open one.
struct ComparedPage: View {
    let model: CompareModel
    let side: ComparedSide
    @Binding var zoom: Double
    @State private var image: (page: Int, image: CGImage)?
    @State private var problem: String?
    @State private var position = ScrollPosition()
    @State private var zoomAtPinchStart: Double?
    @Environment(\.displayScale) private var displayScale

    static let zoomRange = 1.0...4.0
    private static let margin = 16.0

    private var page: Int? { side == .this ? model.current?.page : model.current?.otherPage }

    var body: some View {
        if let page, let document = model.side(side) {
            GeometryReader { geometry in
                let size = document.facts.pages[page - 1].displaySize
                let scale = max(geometry.size.width - Self.margin * 2, 50) * zoom / size.width
                let shown = CGSize(width: size.width * scale, height: size.height * scale)
                ScrollView([.horizontal, .vertical]) {
                    ZStack(alignment: .topLeading) {
                        Color.white
                        if let image, image.page == page {
                            Image(decorative: image.image, scale: 1)
                                .resizable()
                                .interpolation(.high)
                        } else if let problem {
                            ContentUnavailableView("Can’t Show This Page", systemImage: "exclamationmark.triangle", description: Text(problem))
                        } else {
                            ProgressView().frame(maxWidth: .infinity, maxHeight: .infinity)
                        }
                        marks(on: page, scale: scale)
                    }
                    .environment(\.colorScheme, .light)
                    .frame(width: shown.width, height: shown.height)
                    .shadow(color: .black.opacity(0.18), radius: 6, y: 2)
                    .padding(Self.margin)
                    .frame(minWidth: geometry.size.width, minHeight: geometry.size.height, alignment: .top)
                    .accessibilityElement()
                    .accessibilityLabel(label(page))
                    .accessibilityAddTraits(.isImage)
                }
                .scrollPosition($position)
                .simultaneousGesture(pinch)
                .task(id: RenderRequest(page: page, pixels: (shown.width * displayScale).rounded(), side: side)) {
                    await render(page, of: document, pixelWidth: shown.width * displayScale)
                }
                .onAppear { reveal(page, scale: scale, shown: shown, in: geometry.size) }
                .onChange(of: model.selection.current) { reveal(page, scale: scale, shown: shown, in: geometry.size) }
                .onChange(of: geometry.size) { reveal(page, scale: scale, shown: shown, in: geometry.size) }
                .onChange(of: zoom) { if zoomAtPinchStart == nil { reveal(page, scale: scale, shown: shown, in: geometry.size) } }
            }
        } else {
            ContentUnavailableView("No Matching Page", systemImage: "doc", description: Text("This page is only in the other document."))
        }
    }

    private struct RenderRequest: Equatable {
        let page: Int
        let pixels: Double
        let side: ComparedSide
    }

    private func label(_ page: Int) -> Text {
        side == .this ? Text("Page \(page), this document") : Text("Page \(page), other document")
    }

    private func marks(on page: Int, scale: Double) -> some View {
        ForEach(model.marks(on: side, page: page), id: \.index) { index, difference, areas in
            let isOpen = index == model.selection.current
            ForEach(areas.indices, id: \.self) { area in
                let rect = CGRect(x: areas[area].x * scale, y: areas[area].y * scale, width: areas[area].width * scale, height: areas[area].height * scale)
                    .insetBy(dx: -3, dy: -2)
                RoundedRectangle(cornerRadius: 3)
                    .fill(difference.kind.color.opacity(isOpen ? 0.22 : 0.1))
                    .strokeBorder(difference.kind.color.opacity(isOpen ? 1 : 0.45), lineWidth: isOpen ? 2 : 1)
                    .contentShape(.rect)
                    .onTapGesture { model.select(index) }
                    .frame(width: rect.width, height: rect.height)
                    .offset(x: rect.minX, y: rect.minY)
            }
        }
    }

    private var pinch: some Gesture {
        MagnifyGesture()
            .onChanged { value in
                let start = zoomAtPinchStart ?? zoom
                zoomAtPinchStart = start
                zoom = min(max(start * value.magnification, Self.zoomRange.lowerBound), Self.zoomRange.upperBound)
            }
            .onEnded { _ in zoomAtPinchStart = nil }
    }

    /// Brings the open difference to the upper middle of the view, or the top of the page when it has no exact place.
    private func reveal(_ page: Int, scale: Double, shown: CGSize, in view: CGSize) {
        let areas = side == .this ? model.current?.areas : model.current?.otherAreas
        var point = CGPoint.zero
        if let area = areas?.first {
            let middle = CGPoint(x: (area.x + area.width / 2) * scale + Self.margin, y: (area.y + area.height / 2) * scale + Self.margin)
            point.x = min(max(middle.x - view.width / 2, 0), max(shown.width + Self.margin * 2 - view.width, 0))
            point.y = min(max(middle.y - view.height * 0.4, 0), max(shown.height + Self.margin * 2 - view.height, 0))
        }
        withAnimation(.easeOut(duration: 0.2)) { position.scrollTo(point: point) }
    }

    private func render(_ page: Int, of document: CompareModel.Document, pixelWidth: Double) async {
        problem = nil
        // A pinch asks for many sizes; only the one it ends at is drawn. The first image of a page doesn't wait.
        if image?.page == page { try? await Task.sleep(for: .milliseconds(150)) }
        guard !Task.isCancelled else { return }
        let scale = document.facts.renderScale(page: page, fillingPixelWidth: pixelWidth)
        let size = document.facts.pageImageSize(page: page, scale: scale)
        do {
            let rendered = try await document.engine.renderRegion(page, scale: scale, x: 0, y: 0, width: size.width, height: size.height)
            if !Task.isCancelled { image = (page, rendered) }
        } catch {
            if !Task.isCancelled { problem = error.localizedDescription }
        }
    }
}
