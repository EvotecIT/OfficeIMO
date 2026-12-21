import Foundation
import Observation

/// The tools chosen on a start screen for PDFs being opened, which each PDF's window takes when it appears.
@MainActor @Observable
final class ToolRequest {
    static let shared = ToolRequest()

    private struct Request {
        let id = UUID()
        let tool: StudioTool
        let made = ContinuousClock.now
    }

    private(set) var id = UUID()
    /// By file, so opening one PDF never drops the tool chosen for another.
    @ObservationIgnored private var pending: [String: Request] = [:]

    /// Returns the request, for cancelling it when the file doesn't open.
    @discardableResult
    func set(_ tool: StudioTool, for url: URL) -> UUID {
        let request = Request(tool: tool)
        pending[key(url)] = request
        id = request.id
        return request.id
    }

    /// The tool requested for this file, once. A file that never opened has no window to take its tool, and the system
    /// doesn't always say so: after a minute, opening the file is a new choice.
    func take(for url: URL?) -> StudioTool? {
        guard let request = url.flatMap({ pending.removeValue(forKey: key($0)) }),
              request.made.duration(to: .now) < .seconds(60) else { return nil }
        return request.tool
    }

    /// Forgets the tool for a file that opens without one.
    func cancel(for url: URL) { pending[key(url)] = nil }

    /// Forgets one request, and leaves a newer one for the same file.
    func cancel(_ request: UUID) {
        pending = pending.filter { $0.value.id != request }
    }

    private func key(_ url: URL) -> String { url.resolvingSymlinksInPath().path }
}
