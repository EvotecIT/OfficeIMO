#if os(macOS)
import AppKit
import SwiftUI

/// The first window on the Mac: opening a document, the recent ones, and every tool. The document scene's own launch is
/// an open panel, which says nothing about what else the app does.
struct StartWindow: View {
    static let id = "start"

    @Environment(\.openWindow) private var openWindow
    @Environment(\.newDocument) private var newDocument
    @State private var query = ""
    private let recents = NSDocumentController.shared.recentDocumentURLs

    var body: some View {
        NavigationSplitView {
            sidebar
                .navigationSplitViewColumnWidth(min: 220, ideal: 240, max: 300)
        } detail: {
            ToolGallery(query: query, start: start)
                .navigationTitle("Tools")
        }
        .searchable(text: $query)
        .frame(minWidth: 760, minHeight: 480)
    }

    private var sidebar: some View {
        List {
            Section {
                VStack(alignment: .leading, spacing: 12) {
                    HStack(spacing: 10) {
                        Image(nsImage: NSApp.applicationIconImage)
                            .resizable()
                            .frame(width: 40, height: 40)
                            .accessibilityHidden(true)
                        Text(verbatim: "OfficeIMO Studio")
                            .font(.title3.weight(.semibold))
                    }
                    Button { NSDocumentController.shared.openDocument(nil) } label: {
                        Label("Open…", systemImage: "folder").frame(maxWidth: .infinity)
                    }
                    .buttonStyle(.borderedProminent)
                    .controlSize(.large)
                }
                .padding(.bottom, 8)
            }
            Section("Recent") {
                if recents.isEmpty {
                    Text("No recent documents").foregroundStyle(.secondary)
                }
                ForEach(recents, id: \.self) { url in
                    Button { open(url) } label: {
                        Label(url.deletingPathExtension().lastPathComponent, systemImage: "doc.richtext")
                            .lineLimit(1)
                            .frame(maxWidth: .infinity, alignment: .leading)
                            .contentShape(.rect)
                    }
                    .buttonStyle(.plain)
                    .help(url.path(percentEncoded: false))
                }
            }
        }
    }

    private func start(_ tool: StudioTool) {
        switch tool {
        case .convert: ConversionSources.convert(newDocument)
        case .combine: ConversionSources.newDocumentFromFiles(newDocument)
        case .images: ScanSources.newDocumentFromImageFiles(newDocument)
        case .blank: newDocument { StudioDocument() }
        case .sample: SampleDocument.open(newDocument)
        case .templates: openWindow(id: TemplateLibrary.id)
        case .projectSchedules: openWindow(id: "project-workbench")
        case .cleanForSharing: openWindow(id: ShareCleaner.id)
        case .scan: break
        default: choosePDF(for: tool)
        }
    }

    private func choosePDF(for tool: StudioTool) {
        let panel = NSOpenPanel()
        panel.allowedContentTypes = [.pdf]
        panel.message = String(localized: "Choose a PDF for “\(String(localized: tool.title))”.")
        Task {
            guard await panel.begin() == .OK, let url = panel.url else { return }
            open(url, request: ToolRequest.shared.set(tool, for: url))
        }
    }

    private func open(_ url: URL, request: UUID? = nil) {
        if request == nil { ToolRequest.shared.cancel(for: url) }
        NSDocumentController.shared.openDocument(withContentsOf: url, display: true) { _, _, error in
            guard let error else { return }
            if let request { ToolRequest.shared.cancel(request) }
            NSAlert(error: error).runModal()
        }
    }
}

/// Keeps the Mac from opening a panel or an untitled document at launch, as the start window takes their place.
final class StudioAppDelegate: NSObject, NSApplicationDelegate {
    func applicationShouldOpenUntitledFile(_ sender: NSApplication) -> Bool { false }
}
#endif
