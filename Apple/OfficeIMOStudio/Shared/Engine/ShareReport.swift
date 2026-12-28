import Foundation
import OfficeIMOStudioEngine
import UniformTypeIdentifiers

/// The hidden data the engine found in a file, and the copies it makes without it.
struct ShareReport: Sendable {
    struct Item: Decodable, Identifiable, Sendable {
        let id: String
        let count: Int
        let selected: Bool
        let canRemove: Bool
        let examples: [String]
    }

    struct Outcome: Decodable, Identifiable, Sendable {
        let id: String
        let removed: Int
        let kept: Int
        let chosen: Bool
    }

    private struct Info: Decodable {
        let items: [Item]
        let wholeFileCredentials: Bool
    }

    private struct Cleaned: Decodable {
        let complete: Bool
        let items: [Outcome]
    }

    struct Copy: Sendable {
        let data: Data
        /// Whether nothing the user chose to remove is still in the copy.
        let isComplete: Bool
        let items: [Outcome]
    }

    let fileName: String
    let bytes: Data
    let items: [Item]
    /// Credentials that cover every byte, which no changed copy can keep.
    let hasWholeFileCredentials: Bool

    static let contentTypes: [UTType] = [
        "docx", "docm", "dotx", "dotm", "xlsx", "xlsm", "xltx", "xltm", "pptx", "pptm", "potx", "potm", "ppsx", "ppsm",
        "vsdx", "odt", "ods", "odp", "epub", "pdf", "jpg", "png", "webp", "gif", "tiff", "heic", "heif", "avif"
    ].compactMap { UTType(filenameExtension: $0) }

    static func inspect(_ url: URL) async throws -> Self {
        try await perform { cancellation in
            let scoped = url.startAccessingSecurityScopedResource()
            defer { if scoped { url.stopAccessingSecurityScopedResource() } }
            if let size = try url.resourceValues(forKeys: [.fileSizeKey]).fileSize, size > 256 * 1024 * 1024 { throw CocoaError(.fileReadTooLarge) }
            let data = try Data(contentsOf: url)
            let fileName = url.lastPathComponent
            var result: UnsafeMutablePointer<CChar>?
            var error: UnsafeMutablePointer<CChar>?
            let status = data.withUnsafeBytes { bytes in
                officeimo_share_inspect_json(bytes.bindMemory(to: UInt8.self).baseAddress, bytes.count, fileName, cancellation, &result, &error)
            }
            try check(status, error)
            let info = try JSONDecoder().decode(Info.self, from: Data((takeString(result) ?? "{}").utf8))
            return Self(fileName: fileName, bytes: data, items: info.items, hasWholeFileCredentials: info.wholeFileCredentials)
        }
    }

    func cleaned(removing ids: Set<String>) async throws -> Copy {
        let categories = ids.sorted().joined(separator: ",")
        return try await Self.perform { cancellation in
            var output: UnsafeMutablePointer<UInt8>?
            var count = 0
            var result: UnsafeMutablePointer<CChar>?
            var error: UnsafeMutablePointer<CChar>?
            let status = bytes.withUnsafeBytes { input in
                officeimo_share_clean(input.bindMemory(to: UInt8.self).baseAddress, input.count, fileName, categories,
                                      cancellation, &output, &count, &result, &error)
            }
            try check(status, error)
            defer { officeimo_free(output) }
            let info = try JSONDecoder().decode(Cleaned.self, from: Data((takeString(result) ?? "{}").utf8))
            guard let output else { throw CocoaError(.fileWriteUnknown) }
            return Copy(data: Data(bytes: output, count: count), isComplete: info.complete, items: info.items)
        }
    }

    private static func perform<T: Sendable>(_ action: @Sendable @escaping (officeimo_cancellation) throws -> T) async throws -> T {
        try await EngineRuntime.ready()
        let cancellation = officeimo_cancellation_create()
        defer { officeimo_cancellation_free(cancellation) }
        return try await withTaskCancellationHandler {
            try await Engine.run { try action(cancellation) }
        } onCancel: {
            officeimo_cancellation_cancel(cancellation)
        }
    }
}
