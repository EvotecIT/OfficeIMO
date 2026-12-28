import CoreGraphics
import Foundation
import ImageIO

/// A document read as flowing text: headings, paragraphs, lists, tables and pictures, each with the page it is on.
struct ReadingText {
    struct Run: Decodable {
        let text: String
        var bold: Bool?
        var italic: Bool?
        var link: String?
    }

    struct Block: Decodable {
        let page: Int
        let kind: String
        var level: Int?
        var text: [Run]?
        var marker: String?
        var rows: [[String]]?
        var image: String?
    }

    struct Part: Identifiable {
        enum Content {
            case heading(level: Int, AttributedString)
            case paragraph(AttributedString)
            case footnote(AttributedString)
            case item(marker: String, level: Int, AttributedString)
            case table([[String]])
            case picture(URL, size: CGSize, description: String?)
            case noText
            case missingPicture
        }

        let id: Int
        let page: Int
        let content: Content
    }

    let revision: Int64
    let parts: [Part]
    /// Holds the pictures, and is removed with the document's window.
    let folder: URL

    /// Whether any page has text; scans have none until they are made searchable.
    var hasText: Bool {
        parts.contains { if case .noText = $0.content { false } else { true } }
    }

    init(file: URL, folder: URL, revision: Int64) throws {
        self.folder = folder
        self.revision = revision
        let blocks = try JSONDecoder().decode([Block].self, from: Data(contentsOf: file))
        parts = blocks.enumerated().compactMap { index, block in
            Self.content(block, folder: folder).map { Part(id: index, page: block.page, content: $0) }
        }
    }

    /// The first part on a page, or on the nearest one before it that has any.
    func firstPart(onPage page: Int) -> Part? {
        parts.first { $0.page == page } ?? parts.last { $0.page < page } ?? parts.first
    }

    private static func content(_ block: Block, folder: URL) -> Part.Content? {
        let text = attributed(block.text ?? [])
        switch block.kind {
        case "heading": return .heading(level: block.level ?? 1, text)
        case "paragraph": return .paragraph(text)
        case "footnote": return .footnote(text)
        case "item": return .item(marker: block.marker ?? "•", level: block.level ?? 0, text)
        case "table": return block.rows.map { .table($0) }
        case "image":
            guard let name = block.image, !name.contains("/") else { return nil }
            let url = folder.appending(path: name)
            // Rules and bullets saved as tiny pictures only interrupt the text.
            guard let size = pixelSize(url), min(size.width, size.height) >= 24 else { return nil }
            return .picture(url, size: size, description: block.text?.map(\.text).joined())
        case "noText": return .noText
        case "missingImage": return .missingPicture
        default: return nil
        }
    }

    private static func attributed(_ runs: [Run]) -> AttributedString {
        var result = AttributedString()
        for run in runs {
            var part = AttributedString(run.text)
            var intent = InlinePresentationIntent()
            if run.bold == true { intent.insert(.stronglyEmphasized) }
            if run.italic == true { intent.insert(.emphasized) }
            if !intent.isEmpty { part.inlinePresentationIntent = intent }
            if let link = run.link { part.link = URL(string: link) }
            result += part
        }
        return result
    }

    private static func pixelSize(_ url: URL) -> CGSize? {
        guard let source = CGImageSourceCreateWithURL(url as CFURL, nil),
              let properties = CGImageSourceCopyPropertiesAtIndex(source, 0, nil) as? [CFString: Any],
              let width = properties[kCGImagePropertyPixelWidth] as? Double,
              let height = properties[kCGImagePropertyPixelHeight] as? Double, width > 0, height > 0 else { return nil }
        return CGSize(width: width, height: height)
    }
}

extension DocumentSession {
    /// Reads the document as flowing text, once for each revision.
    func readText() async throws -> ReadingText {
        if let readingText, readingText.revision == revision { return readingText }
        guard let engine else { throw CancellationError() }
        let revision = revision
        let folder = StudioTemporaryFiles.root.appending(path: "Reading/\(UUID().uuidString)", directoryHint: .isDirectory)
        do {
            try FileManager.default.createDirectory(at: folder, withIntermediateDirectories: true)
            let result = try await engine.writeResult(WriteRequest(export: .init(format: "reading", path: folder.path)))
            guard let file = result.files.first else { throw CocoaError(.fileNoSuchFile) }
            let text = try await Task.detached { try ReadingText(file: URL(filePath: file), folder: folder, revision: revision) }.value
            try Task.checkCancellation()
            forgetReadingText()
            readingText = text
            return text
        } catch {
            try? FileManager.default.removeItem(at: folder)
            throw error
        }
    }

    func forgetReadingText() {
        if let readingText { try? FileManager.default.removeItem(at: readingText.folder) }
        readingText = nil
    }
}
