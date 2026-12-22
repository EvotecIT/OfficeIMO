import Foundation

/// What a file converts to, from officeimo_conversion_sources_json.
struct ConversionTarget: Decodable, Hashable, Identifiable, Sendable {
    let route: String
    let name: String
    let `extension`: String

    var id: String { `extension` }
    /// The extension as file names and types use it, without the dot.
    var fileExtension: String { String(`extension`.drop { $0 == "." }) }
}

/// A document format that converts, with its most useful target first.
struct ConversionSource: Decodable, Sendable {
    let `extension`: String
    let name: String
    let targets: [ConversionTarget]
}

struct ConversionSourceList: Decodable, Sendable {
    let sources: [ConversionSource]

    /// The format of a file by its name. The longest extension wins, as "book.fb2.zip" is a FictionBook and not a ZIP file.
    func source(forFileNamed name: String) -> ConversionSource? {
        let name = name.lowercased()
        return sources.filter { name.hasSuffix($0.extension.lowercased()) }.max { $0.extension.count < $1.extension.count }
    }

    /// The name of a file without the extension that names its format.
    func baseName(ofFileNamed name: String) -> String {
        guard let source = source(forFileNamed: name), name.count > source.extension.count else {
            return (name as NSString).deletingPathExtension
        }
        return String(name.dropLast(source.extension.count))
    }
}

/// How far a conversion has come. The engine doesn't know how much of the document is left, so there is no percentage.
enum ConversionStage: String, Sendable {
    case reading = "validate"
    case converting = "execute"
    case checking = "validate-output"
    case saving = "publish"
}
