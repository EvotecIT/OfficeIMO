import CoreGraphics
import Foundation

/// The part of a document in view: a page, and where the view's top and middle are on it as shares of the page's size,
/// so the place holds when the zoom or the window changes.
struct ReadingPlace: Codable, Equatable {
    var page = 1
    var x = 0.0
    var y = 0.0
    /// The zoom as a multiple of the fit-to-width zoom.
    var zoom = 1.0

    init(page: Int, zoom: Double = 1) {
        self.page = page
        self.zoom = zoom
    }

    init(visible: CGRect, frame: CGRect, page: Int, zoom: Double) {
        self.page = page
        self.zoom = zoom
        x = (visible.midX - frame.midX) / max(frame.width, 1)
        y = (visible.minY - frame.minY) / max(frame.height, 1)
    }

    /// The top middle of the view, in the coordinates of the page's frame.
    func point(in frame: CGRect) -> CGPoint {
        CGPoint(x: frame.midX + x * frame.width, y: frame.minY + y * frame.height)
    }
}

/// Where documents were left, so that opening one again continues there. Files are known by a digest of their location,
/// as for recovery copies, and only the latest are kept.
enum ReadingPlaces {
    private struct Entry: Codable {
        let file: String
        let place: ReadingPlace
    }

    private static let key = "ReadingPlaces"
    private static let limit = 200

    static func place(for url: URL?) -> ReadingPlace? {
        guard let file = StudioDocument.recoveryIdentity(for: url) else { return nil }
        return entries.last { $0.file == file }?.place
    }

    static func keep(_ place: ReadingPlace, for url: URL?) {
        guard let file = StudioDocument.recoveryIdentity(for: url) else { return }
        let kept = entries.filter { $0.file != file }.suffix(limit - 1) + [Entry(file: file, place: place)]
        UserDefaults.standard.set(try? JSONEncoder().encode(Array(kept)), forKey: key)
    }

    private static var entries: [Entry] {
        UserDefaults.standard.data(forKey: key).flatMap { try? JSONDecoder().decode([Entry].self, from: $0) } ?? []
    }
}
