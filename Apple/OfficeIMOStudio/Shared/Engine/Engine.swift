import Foundation
import OfficeIMOStudioEngine

/// The status codes of the engine's C interface.
enum EngineStatus: Int32, Sendable {
    case ok = 0
    case failed = 1
    case cancelled = 2
    case invalidArgument = 3
    case passwordRequired = 4
    case invalidPassword = 5
    case unsupported = 6
    case notFound = 7
    case notInitialized = 8
}

/// A failed engine call: its status, so the app can respond without parsing text, and the engine's message.
struct EngineError: LocalizedError, Sendable {
    let status: EngineStatus?
    let code: Int32
    let message: String

    var errorDescription: String? { message }
}

/// Process-wide engine calls. Every call blocks, so each runs on a background queue.
enum Engine {
    private static let queue = DispatchQueue(label: "OfficeIMO.Engine", qos: .userInitiated)
    /// A conversion can take minutes and stops only between its steps, so it never holds up other calls or conversions.
    private static let conversionQueue = DispatchQueue(label: "OfficeIMO.Conversion", qos: .userInitiated, attributes: .concurrent)

    /// The ABI required by this host's JSON requests, independent of a previously built framework's header.
    static let expectedAbiVersion: Int32 = 4

    /// Reads the library's ABI version; the first call into the library also starts its runtime.
    static func abiVersion() async -> Int32 {
        await run { officeimo_abi_version() }
    }

    static func libraryVersion() async -> String {
        await run { takeString(officeimo_library_version()) ?? "" }
    }

    /// Names the app-owned folder for recovery copies. Call once at launch, before opening documents.
    static func initialize(dataDirectory: URL) async throws {
        try await run {
            guard officeimo_abi_version() == expectedAbiVersion else {
                throw EngineError(status: .unsupported, code: EngineStatus.unsupported.rawValue,
                                  message: String(localized: "Studio and its document engine are incompatible. Update or reinstall the app."))
            }
            try FileManager.default.createDirectory(at: dataDirectory, withIntermediateDirectories: true)
            var error: UnsafeMutablePointer<CChar>?
            let status = dataDirectory.path.withCString { officeimo_initialize($0, &error) }
            try check(status, error)
        }
    }

    /// Makes a PDF at url from scanned page images and the words recognized on them.
    static func createPDFFromScan(_ request: ScanRequest, at url: URL) async throws -> ScanSummary {
        try Task.checkCancellation()
        let json = String(decoding: try JSONEncoder().encode(request), as: UTF8.self)
        let path = url.path
        let cancellation = officeimo_cancellation_create()
        defer { officeimo_cancellation_free(cancellation) }
        let summary: String = try await withTaskCancellationHandler {
            try await run {
                var result: UnsafeMutablePointer<CChar>?
                var error: UnsafeMutablePointer<CChar>?
                let status = json.withCString { request in
                    path.withCString { officeimo_create_pdf_from_scan_json(request, $0, cancellation, &result, &error) }
                }
                try check(status, error)
                return takeString(result) ?? "{}"
            }
        } onCancel: {
            officeimo_cancellation_cancel(cancellation)
        }
        try Task.checkCancellation()
        return try JSONDecoder().decode(ScanSummary.self, from: Data(summary.utf8))
    }

    /// The document formats that convert and what each converts to.
    static func conversionSources() async throws -> ConversionSourceList {
        let json: String = try await run {
            var result: UnsafeMutablePointer<CChar>?
            var error: UnsafeMutablePointer<CChar>?
            try check(officeimo_conversion_sources_json(&result, &error), error)
            return takeString(result) ?? "{}"
        }
        return try JSONDecoder().decode(ConversionSourceList.self, from: Data(json.utf8))
    }

    /// Converts the document at input to the format output's extension names.
    static func convert(_ input: URL, to output: URL, password: String? = nil,
                        progress: (@MainActor @Sendable (ConversionStage) -> Void)? = nil) async throws -> ConversionResult {
        let inputPath = input.path
        let outputPath = output.path
        let cancellation = officeimo_cancellation_create()
        defer { officeimo_cancellation_free(cancellation) }
        let json: String = try await withTaskCancellationHandler {
            try await run(on: conversionQueue) {
                let reporter = ConversionReporter(report: progress)
                var result: UnsafeMutablePointer<CChar>?
                var error: UnsafeMutablePointer<CChar>?
                let status = withExtendedLifetime(reporter) {
                    withOptionalCString(password) { password in
                        officeimo_convert_json(inputPath, outputPath, password, { context, stage in
                            guard let context, let stage, let stage = ConversionStage(rawValue: String(cString: stage)) else { return }
                            Unmanaged<ConversionReporter>.fromOpaque(context).takeUnretainedValue().send(stage)
                        }, Unmanaged.passUnretained(reporter).toOpaque(), cancellation, &result, &error)
                    }
                }
                try check(status, error)
                return takeString(result) ?? "{}"
            }
        } onCancel: {
            officeimo_cancellation_cancel(cancellation)
        }
        return try JSONDecoder().decode(ConversionResult.self, from: Data(json.utf8))
    }

    static func run<T: Sendable>(on queue: DispatchQueue = queue, _ work: @escaping @Sendable () throws -> T) async throws -> T {
        try await withCheckedThrowingContinuation { continuation in
            queue.async { continuation.resume(with: Result { try work() }) }
        }
    }

    static func run<T: Sendable>(_ work: @escaping @Sendable () -> T) async -> T {
        await withCheckedContinuation { continuation in
            queue.async { continuation.resume(returning: work()) }
        }
    }
}

/// Carries a conversion's stages from the engine's thread to the main one, in order.
private final class ConversionReporter: Sendable {
    let report: (@MainActor @Sendable (ConversionStage) -> Void)?

    init(report: (@MainActor @Sendable (ConversionStage) -> Void)?) {
        self.report = report
    }

    func send(_ stage: ConversionStage) {
        guard let report else { return }
        DispatchQueue.main.async { MainActor.assumeIsolated { report(stage) } }
    }
}

private func withOptionalCString<T>(_ text: String?, _ body: (UnsafePointer<CChar>?) -> T) -> T {
    guard let text else { return body(nil) }
    return text.withCString(body)
}

/// Turns a status and message from the engine into a thrown error. The message is released either way.
func check(_ status: Int32, _ error: UnsafeMutablePointer<CChar>?) throws {
    let message = takeString(error)
    guard status != EngineStatus.ok.rawValue else { return }
    throw EngineError(status: EngineStatus(rawValue: status), code: status, message: message ?? "The engine reported status \(status).")
}

/// Copies a string the engine returned and releases it.
func takeString(_ pointer: UnsafeMutablePointer<CChar>?) -> String? {
    guard let pointer else { return nil }
    defer { officeimo_free(pointer) }
    return String(cString: pointer)
}

/// Runs a call with an engine cancellation token that follows the current task's cancellation. The engine accepts
/// cancellation from any thread while the call runs.
func withEngineCancellation<T>(
    isolation: isolated (any Actor)? = #isolation,
    _ work: (officeimo_cancellation) throws -> T
) async throws -> T {
    let token = officeimo_cancellation_create()
    defer { officeimo_cancellation_free(token) }
    return try await withTaskCancellationHandler {
        try work(token)
    } onCancel: {
        officeimo_cancellation_cancel(token)
    }
}
