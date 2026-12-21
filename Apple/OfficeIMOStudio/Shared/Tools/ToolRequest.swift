import Foundation
import Observation

/// The tools chosen on a start screen for PDFs being opened, which each PDF's window takes once it is ready.
@MainActor @Observable
final class ToolRequest {
    static let shared = ToolRequest()

    private(set) var id = UUID()
    /// By file, so opening one PDF never drops the tool chosen for another.
    @ObservationIgnored private var pending: [String: StudioTool] = [:]

    func set(_ tool: StudioTool, for url: URL) {
        pending[key(url)] = tool
        id = UUID()
    }

    /// The tool requested for this file, once.
    func take(for url: URL?) -> StudioTool? {
        url.flatMap { pending.removeValue(forKey: key($0)) }
    }

    /// Forgets the tool for a file that opens without one, or doesn't open.
    func cancel(for url: URL?) { _ = take(for: url) }

    private func key(_ url: URL) -> String { url.resolvingSymlinksInPath().path }
}
