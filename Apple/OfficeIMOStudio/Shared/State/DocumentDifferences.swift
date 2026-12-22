import Foundation

/// What differs between two documents at one place, from officeimo_document_compare_json.
enum DifferenceKind: String, Decodable, Sendable {
    case pageAdded, pageRemoved, pageMoved, pageSizeChanged
    case textAdded, textRemoved, textChanged, textMoved
    case imageAdded, imageRemoved, imageChanged, imageMoved
    case layoutChanged, appearanceChanged, unconfirmed

    var category: DifferenceCategory {
        switch self {
        case .textAdded, .textRemoved, .textChanged, .textMoved: .text
        case .imageAdded, .imageRemoved, .imageChanged, .imageMoved: .images
        case .pageAdded, .pageRemoved, .pageMoved, .pageSizeChanged: .pages
        case .layoutChanged, .appearanceChanged, .unconfirmed: .appearance
        }
    }
}

enum DifferenceCategory: String, CaseIterable, Identifiable, Sendable {
    case text, images, pages, appearance

    var id: Self { self }
}

/// One difference. "Added" is only in the other document and "removed" only in the one it is compared with.
struct DocumentDifference: Decodable, Sendable, Equatable {
    /// In points of the page as displayed, from its top-left corner.
    struct Area: Decodable, Sendable, Equatable {
        let x: Double
        let y: Double
        let width: Double
        let height: Double
    }

    let kind: DifferenceKind
    let page: Int?
    let otherPage: Int?
    let areas: [Area]
    let otherAreas: [Area]
    let text: String?
    let otherText: String?
}

struct DocumentComparison: Decodable, Sendable, Equatable {
    let isTextComplete: Bool
    let differences: [DocumentDifference]

    /// The kinds of difference there are, in the order the filter lists them.
    var categories: [DifferenceCategory] {
        let found = Set(differences.map(\.kind.category))
        return DifferenceCategory.allCases.filter(found.contains)
    }

    /// The positions of the differences a filter shows; nil shows them all.
    func indices(in category: DifferenceCategory?) -> [Int] {
        differences.indices.filter { category == nil || differences[$0].kind.category == category }
    }
}

/// Which difference is open, and the ones before and after it among those shown.
struct DifferenceSelection: Equatable, Sendable {
    private(set) var shown: [Int]
    private(set) var current: Int?

    init(shown: [Int] = [], current: Int? = nil) {
        self.shown = shown
        self.current = current ?? shown.first
    }

    /// The current difference's place in the list, counted from 1.
    var position: Int? { current.flatMap(shown.firstIndex(of:)).map { $0 + 1 } }
    var canGoBack: Bool { (position ?? 1) > 1 }
    var canGoForward: Bool { position.map { $0 < shown.count } ?? false }

    mutating func select(_ index: Int) {
        if shown.contains(index) { current = index }
    }

    mutating func move(by step: Int) {
        guard let position, shown.indices.contains(position - 1 + step) else { return }
        current = shown[position - 1 + step]
    }

    /// Shows other differences, staying at the current one, or the next after it, when it can.
    mutating func show(_ indices: [Int]) {
        shown = indices
        guard let current, !indices.contains(current) else {
            if self.current == nil { self.current = indices.first }
            return
        }
        self.current = indices.first { $0 > current } ?? indices.last
    }
}
