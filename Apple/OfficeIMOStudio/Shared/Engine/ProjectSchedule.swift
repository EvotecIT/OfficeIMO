import Foundation
import OfficeIMOStudioEngine

struct ProjectSchedule: Sendable {
    struct Row: Decodable, Identifiable, Sendable {
        let uid: Int32
        let name: String
        let storedStart: String?
        let storedFinish: String?
        let summary: Bool
        var id: Int32 { uid }
    }

    struct Info: Decodable, Sendable {
        let format: String
        let `extension`: String
        let tasks: [Row]
        let resources: Int
        let assignments: Int
        let notices: String
    }

    let fileName: String
    let bytes: Data
    let info: Info

    static func open(_ url: URL) async throws -> Self {
        try await perform { cancellation in
            let scoped = url.startAccessingSecurityScopedResource()
            defer { if scoped { url.stopAccessingSecurityScopedResource() } }
            let file = try FileHandle(forReadingFrom: url)
            defer { try? file.close() }
            let limit = 16 * 1024 * 1024
            var data = Data()
            while data.count <= limit, let chunk = try file.read(upToCount: min(65536, limit + 1 - data.count)), !chunk.isEmpty {
                data.append(chunk)
            }
            guard data.count <= limit else { throw CocoaError(.fileReadTooLarge) }
            let fileName = url.lastPathComponent
            var result: UnsafeMutablePointer<CChar>?
            var error: UnsafeMutablePointer<CChar>?
            let status = data.withUnsafeBytes { bytes in
                officeimo_project_inspect_json(bytes.bindMemory(to: UInt8.self).baseAddress, bytes.count, fileName,
                                               cancellation, &result, &error)
            }
            try check(status, error)
            let json = takeString(result) ?? "{}"
            return Self(fileName: fileName, bytes: data,
                        info: try JSONDecoder().decode(Info.self, from: Data(json.utf8)))
        }
    }

    func renaming(_ uid: Int32, to name: String) async throws -> Data {
        try await Self.perform { cancellation in
            var output: UnsafeMutablePointer<UInt8>?
            var count = 0
            var error: UnsafeMutablePointer<CChar>?
            let status = bytes.withUnsafeBytes { input in
                officeimo_project_rename(input.bindMemory(to: UInt8.self).baseAddress, input.count, fileName,
                                         uid, name, cancellation, &output, &count, &error)
            }
            try check(status, error)
            guard let output else { throw CocoaError(.fileWriteUnknown) }
            defer { officeimo_free(output) }
            return Data(bytes: output, count: count)
        }
    }

    private static func perform<T: Sendable>(_ action: @Sendable @escaping (officeimo_cancellation) throws -> T) async throws -> T {
        let cancellation = officeimo_cancellation_create()
        defer { officeimo_cancellation_free(cancellation) }
        return try await withTaskCancellationHandler {
            try await Engine.run { try action(cancellation) }
        } onCancel: {
            officeimo_cancellation_cancel(cancellation)
        }
    }
}
