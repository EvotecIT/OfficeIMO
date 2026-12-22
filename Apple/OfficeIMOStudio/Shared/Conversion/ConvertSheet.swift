import SwiftUI
import UniformTypeIdentifiers

/// Convert: what the chosen file should become, the conversion with its progress and Cancel, and saving or sharing the
/// result. A PDF goes straight to a document window, where it can be read, edited and saved.
struct ConvertSheet: View {
    @State private var model: ConvertModel
    @State private var isSaving = false
    @State private var problem: String?
    private let close: @MainActor (URL?) -> Void

    /// close receives the PDF to open, or nil when there is none.
    init(input: URL, close: @escaping @MainActor (URL?) -> Void) {
        _model = State(initialValue: ConvertModel(input: input))
        self.close = close
    }

    var body: some View {
        NavigationStack {
            Form {
                Section {
                    FileSummary(name: model.name, detail: model.input.fileSize, symbol: "doc")
                }
                switch model.phase {
                case .loading: EmptyView()
                case .choosing: choices
                case .converting(let stage): progress(stage)
                case .finished(let result): finished(result)
                }
            }
            .formStyle(.grouped)
            .navigationTitle("Convert")
            #if os(iOS)
            .navigationBarTitleDisplayMode(.inline)
            // iOS 27 adds a Back button to a sheet over a document, next to the sheet's own buttons.
            .navigationBarBackButtonHidden()
            #endif
            .toolbar { buttons }
        }
        #if os(macOS)
        .frame(width: 460, height: 520)
        #endif
        .task { await model.load() }
        // Only a running conversion: a Save or Share panel over the whole screen also hides the sheet for a while.
        .onDisappear { model.cancel() }
        .fileExporter(isPresented: $isSaving, document: model.result?.file.document, contentType: model.result?.file.contentType ?? .data,
                      defaultFilename: model.result?.file.name) { result in
            switch result {
            case .success: model.isSaved = true
            case .failure(let error): if (error as? CocoaError)?.code != .userCancelled { problem = error.localizedDescription }
            }
        }
        .alert("Couldn’t Save the File", isPresented: Binding { problem != nil } set: { if !$0 { problem = nil } }) {
            Button("OK") {}
        } message: {
            Text(problem ?? "")
        }
    }

    @ToolbarContentBuilder private var buttons: some ToolbarContent {
        switch model.phase {
        case .finished:
            ToolbarItem(placement: .confirmationAction) { Button("Done") { close(nil) } }
        case .converting:
            ToolbarItem(placement: .cancellationAction) { Button("Cancel") { model.cancel() } }
        case .loading, .choosing:
            ToolbarItem(placement: .cancellationAction) { Button("Cancel") { close(nil) } }
            ToolbarItem(placement: .confirmationAction) {
                Button("Convert", action: convert)
                    .disabled(!model.canConvert)
                    .accessibilityIdentifier(StudioAccessibilityID.convertStart)
            }
        }
    }

    @ViewBuilder private var choices: some View {
        if let message = model.message {
            Section {
                Label(message, systemImage: "exclamationmark.triangle.fill").foregroundStyle(.red)
            }
        }
        if model.needsPassword {
            Section {
                SecureField("Password", text: $model.password).onSubmit(convert)
            } footer: {
                Text("This document is protected. Enter its password to convert it.")
            }
        }
        if !model.targets.isEmpty {
            Section {
                Picker("Convert to", selection: $model.target) {
                    ForEach(model.targets) { target in
                        VStack(alignment: .leading, spacing: 2) {
                            target.title
                            if let detail = target.detail { Text(detail).font(.footnote).foregroundStyle(.secondary) }
                        }
                        .tag(target as ConversionTarget?)
                    }
                }
                .pickerStyle(.inline)
                .labelsHidden()
            } header: {
                Text("Convert to")
            } footer: {
                Text("The original stays as it is.")
            }
        }
    }

    private func progress(_ stage: ConversionStage) -> some View {
        Section {
            VStack(alignment: .leading, spacing: 10) {
                ProgressView().progressViewStyle(.linear)
                Text(stage.title).foregroundStyle(.secondary)
            }
            .padding(.vertical, 6)
            .accessibilityElement(children: .combine)
        } footer: {
            Text("A long document can take a few minutes.")
        }
    }

    @ViewBuilder private func finished(_ result: ConvertModel.Result) -> some View {
        Section {
            FileSummary(name: result.file.name, detail: result.url.fileSize, symbol: "checkmark.circle.fill", tint: .green)
            Button("Save…", systemImage: "square.and.arrow.down") { isSaving = true }
            ShareLink(item: result.url) { Label("Share…", systemImage: "square.and.arrow.up") }
        } footer: {
            if model.isSaved { Text("Saved") }
        }
        if let notes = result.file.notes {
            Section {
                ForEach(notes.split(separator: "\n").map(String.init), id: \.self) { Text($0).foregroundStyle(.secondary) }
            } header: {
                Text("Converted with Notes")
            }
        }
        Section {
            Button("Convert to Another Format") { model.chooseAgain() }
        }
    }

    private func convert() {
        model.convert { pdf in close(pdf) }
    }
}

/// A file's name with its size under it.
private struct FileSummary: View {
    let name: String
    let detail: String?
    let symbol: String
    var tint: Color = .accentColor

    var body: some View {
        HStack(spacing: 12) {
            Image(systemName: symbol).font(.title2).foregroundStyle(tint).accessibilityHidden(true)
            VStack(alignment: .leading, spacing: 2) {
                Text(verbatim: name).lineLimit(2).truncationMode(.middle)
                if let detail { Text(verbatim: detail).font(.footnote).foregroundStyle(.secondary) }
            }
        }
        .accessibilityElement(children: .combine)
    }
}

@MainActor @Observable
final class ConvertModel {
    struct Result {
        let url: URL
        let file: ExportedFile
    }

    enum Phase {
        case loading, choosing, converting(ConversionStage), finished(Result)
    }

    let input: URL
    private(set) var phase = Phase.loading
    private(set) var targets: [ConversionTarget] = []
    private(set) var message: String?
    private(set) var needsPassword = false
    var target: ConversionTarget?
    var password = ""
    var isSaved = false
    private var work: Task<Void, Never>?
    /// The engine stops a cancelled conversion between its steps, so what an earlier attempt still reports is ignored.
    private var attempt = 0

    init(input: URL) { self.input = input }

    var name: String { input.lastPathComponent }
    var canConvert: Bool { target != nil && (!needsPassword || !password.isEmpty) }
    var result: Result? { if case .finished(let result) = phase { result } else { nil } }

    func load() async {
        guard case .loading = phase else { return }
        do {
            try await EngineRuntime.ready()
            if let source = try await Engine.conversionSources().source(forFileNamed: name) {
                targets = source.targets
                target = targets.first
            } else {
                message = String(localized: "“\(name)” isn’t a format OfficeIMO Studio converts.")
            }
        } catch {
            message = error.localizedDescription
        }
        phase = .choosing
    }

    func convert(openPDF: @escaping @MainActor (URL) -> Void) {
        guard case .choosing = phase, canConvert, let target else { return }
        message = nil
        isSaved = false
        attempt += 1
        let current = attempt
        let secret = needsPassword ? password : nil
        phase = .converting(.reading)
        work = Task {
            do {
                let converted = try await DocumentConversion.convert(input, to: target.fileExtension, password: secret) { stage in
                    guard self.attempt == current, case .converting = self.phase else { return }
                    self.phase = .converting(stage)
                }
                guard attempt == current else {
                    try? FileManager.default.removeItem(at: converted.url.deletingLastPathComponent())
                    return
                }
                if target.fileExtension == "pdf" {
                    openPDF(converted.url)
                    return
                }
                let folder = converted.url.deletingLastPathComponent()
                // Another app may still be reading a shared file after the sheet closes.
                StudioTemporaryFiles.markReturnedOutput(converted.url)
                var seen = Set<String>()
                let notes = converted.result.notes.map(\.message).filter { seen.insert($0).inserted }.joined(separator: "\n")
                phase = .finished(Result(url: converted.url, file: ExportedFile(
                    document: try ExportedDocument(url: converted.url, stagingFolder: folder), contentType: target.contentType,
                    name: converted.url.lastPathComponent, folder: folder, notes: notes.isEmpty ? nil : notes)))
            } catch {
                guard attempt == current else { return }
                phase = .choosing
                switch (error as? EngineError)?.status {
                case .passwordRequired: needsPassword = true
                case .invalidPassword:
                    needsPassword = true
                    password = ""
                    message = String(localized: "That password isn’t right. Try again.")
                case .cancelled: break
                default: if !(error is CancellationError) { message = error.localizedDescription }
                }
            }
        }
    }

    func cancel() {
        guard case .converting = phase else { return }
        attempt += 1
        work?.cancel()
        phase = .choosing
    }

    func chooseAgain() {
        phase = .choosing
    }
}

extension ConversionTarget {
    /// The name people know the format by; formats without one keep the engine's name.
    var title: Text {
        if let known { return Text(known.title) }
        switch fileExtension {
        case "pdf": return Text(verbatim: "PDF")
        case "epub": return Text("EPUB Book")
        case "csv": return Text("CSV Table")
        default: return Text(verbatim: name)
        }
    }

    var detail: LocalizedStringKey? {
        switch fileExtension {
        case "pdf": "Looks the same everywhere. Opens here to read, mark up and sign."
        case "docx": "Text you can edit in Word and Pages."
        case "xlsx": "Tables you can edit in Excel and Numbers."
        case "pptx": "Slides you can edit in PowerPoint and Keynote."
        case "epub": "For Books and other e-book readers."
        case "azw3": "For Kindle readers and apps."
        case "odt", "ods", "odp": "OpenDocument, for LibreOffice and other office apps."
        default: nil
        }
    }

    private var known: ExportFormat? {
        (ExportFormat.documents + [.text, .markdown]).first { $0.fileExtension == fileExtension }
    }

    var contentType: UTType { known?.contentType ?? UTType(filenameExtension: fileExtension) ?? .data }

    /// Every other type Convert writes, which the export panel must know in advance.
    static let contentTypes: [UTType] = ["epub", "csv", "rtf", "azw3", "cbz", "odt", "ods", "odp", "ipynb", "eml", "msg", "mpp", "xml"]
        .compactMap { UTType(filenameExtension: $0) }
}

extension ConversionStage {
    var title: LocalizedStringKey {
        switch self {
        case .reading: "Reading the document…"
        case .converting: "Converting…"
        case .checking: "Checking the result…"
        case .saving: "Finishing…"
        }
    }
}

private extension URL {
    var fileSize: String? {
        (try? resourceValues(forKeys: [.fileSizeKey]).fileSize).map { Int64($0).formatted(.byteCount(style: .file)) }
    }
}
