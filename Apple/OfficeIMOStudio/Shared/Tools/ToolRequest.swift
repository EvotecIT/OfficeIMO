import Foundation
import Observation

/// The tool chosen on a start screen for the PDF being opened, which that PDF's window takes once it is ready.
@MainActor @Observable
final class ToolRequest {
    static let shared = ToolRequest()

    private(set) var id = UUID()
    @ObservationIgnored private var pending: (tool: StudioTool, url: URL)?

    func set(_ tool: StudioTool, for url: URL) {
        pending = (tool, url.resolvingSymlinksInPath())
        id = UUID()
    }

    /// The tool requested for this file, once.
    func take(for url: URL?) -> StudioTool? {
        guard let pending, let url, url.resolvingSymlinksInPath().path == pending.url.path else { return nil }
        self.pending = nil
        return pending.tool
    }

    func cancel() { pending = nil }
}
