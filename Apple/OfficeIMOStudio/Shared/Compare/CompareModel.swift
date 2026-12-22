import Foundation
import Observation
import OfficeIMOStudioEngine

extension EngineDocument {
    /// What differs between a document and this one. It runs on this document's queue, so the other one stays free for
    /// its window's saving meanwhile.
    func differences(from document: EngineDocument) async throws -> DocumentComparison {
        let json: String = try await withEngineCancellation { cancellation in
            var json: UnsafeMutablePointer<CChar>?
            var error: UnsafeMutablePointer<CChar>?
            try withExtendedLifetime(document) {
                try check(officeimo_document_compare_json(document.handle, handle, cancellation, &json, &error), error)
            }
            return takeString(json) ?? "{}"
        }
        return try JSONDecoder().decode(DocumentComparison.self, from: Data(json.utf8))
    }
}

/// The two documents of a comparison.
enum ComparedSide: String, CaseIterable, Identifiable, Sendable {
    case this, other

    var id: Self { self }
}

/// Comparing a window's document with another PDF, from choosing the file to moving through the differences.
@MainActor @Observable
final class CompareModel {
    struct Document {
        let engine: EngineDocument
        let facts: DocumentFacts
        let name: String
    }

    enum Phase {
        case choosing
        case needsPassword(retry: Bool)
        case comparing
        case finished(DocumentComparison)
    }

    let document: Document
    private(set) var other: Document?
    /// The file being compared, also while its password is asked for.
    private(set) var otherName: String?
    private(set) var phase = Phase.choosing
    /// Why the last file couldn't be compared.
    private(set) var problem: String?
    private(set) var selection = DifferenceSelection()
    var filter: DifferenceCategory? {
        didSet { if let comparison { selection.show(comparison.indices(in: filter)) } }
    }

    @ObservationIgnored private var copy: URL?
    @ObservationIgnored private var work: Task<Void, Never>?

    init(document: Document) {
        self.document = document
    }

    var comparison: DocumentComparison? { if case .finished(let comparison) = phase { comparison } else { nil } }
    var current: DocumentDifference? { selection.current.flatMap { index in comparison?.differences[index] } }

    func side(_ side: ComparedSide) -> Document? { side == .this ? document : other }

    func select(_ index: Int) { selection.select(index) }
    func move(by step: Int) { selection.move(by: step) }

    /// The differences marked on a page, with the open one last so it is drawn over the others.
    func marks(on side: ComparedSide, page: Int) -> [(index: Int, difference: DocumentDifference, areas: [DocumentDifference.Area])] {
        guard let comparison else { return [] }
        return selection.shown.compactMap { index in
            let difference = comparison.differences[index]
            guard (side == .this ? difference.page : difference.otherPage) == page else { return nil }
            let areas = side == .this ? difference.areas : difference.otherAreas
            return areas.isEmpty ? nil : (index, difference, areas)
        }
        .sorted { first, _ in first.index != selection.current }
    }

    /// Compares with a PDF the user chose. The engine reads a copy, so the file's security scope is needed only here.
    func compare(with url: URL) {
        reset()
        let folder = StudioTemporaryFiles.root.appending(path: "Comparing/\(UUID().uuidString)", directoryHint: .isDirectory)
        let target = folder.appending(path: url.lastPathComponent)
        copy = target
        otherName = url.lastPathComponent
        phase = .comparing
        work = Task {
            do {
                // A file from iCloud Drive or a server can take a while to arrive.
                try await Engine.run(on: .global(qos: .userInitiated)) {
                    let accessing = url.startAccessingSecurityScopedResource()
                    defer { if accessing { url.stopAccessingSecurityScopedResource() } }
                    try FileManager.default.createDirectory(at: folder, withIntermediateDirectories: true)
                    try FileManager.default.copyItem(at: url, to: target)
                }
                try Task.checkCancellation()
            } catch {
                try? FileManager.default.removeItem(at: folder)
                fail(error)
                return
            }
            await open(password: nil)
        }
    }

    func unlock(password: String) {
        phase = .comparing
        work = Task { await open(password: password) }
    }

    /// Stops, removes the copy and goes back to choosing a file.
    func reset() {
        work?.cancel()
        work = nil
        other = nil
        otherName = nil
        problem = nil
        filter = nil
        phase = .choosing
        if let copy { try? FileManager.default.removeItem(at: copy.deletingLastPathComponent()) }
        copy = nil
    }

    /// Shows why the file panel gave no file.
    func report(_ error: any Error) {
        reset()
        problem = error.localizedDescription
    }

    private func open(password: String?) async {
        guard let copy, let otherName else { return }
        do {
            let engine = try await EngineDocument.open(copy, password: password)
            let facts = try await engine.facts()
            try Task.checkCancellation()
            guard facts.canExtractText else {
                throw CompareProblem(message: String(localized: "“\(otherName)” doesn’t allow its text to be read, so it can’t be compared."))
            }
            let comparison = try await engine.differences(from: document.engine)
            try Task.checkCancellation()
            other = Document(engine: engine, facts: facts, name: otherName)
            selection = DifferenceSelection(shown: comparison.indices(in: nil))
            phase = .finished(comparison)
        } catch let error as EngineError where error.status == .passwordRequired || error.status == .invalidPassword {
            if !Task.isCancelled { phase = .needsPassword(retry: error.status == .invalidPassword) }
        } catch let error as EngineError where error.status == .unsupported {
            fail(CompareProblem(message: String(localized: "These PDFs can’t be compared. They may be too long, or have content OfficeIMO Studio can’t read.")))
        } catch {
            fail(error)
        }
    }

    private func fail(_ error: any Error) {
        // A cancelled comparison was already replaced by what the user did instead.
        guard !Task.isCancelled else { return }
        report(error)
    }
}

private struct CompareProblem: LocalizedError {
    let message: String
    var errorDescription: String? { message }
}
