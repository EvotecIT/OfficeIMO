#if os(iOS)
import SwiftUI
import UIKit

/// The main jobs above the recent files on iPhone and iPad.
struct StartView: View {
    let area: StartArea
    @Environment(\.dynamicTypeSize) private var textSize

    var body: some View {
        let isWide = area.frame.width > 600
        let columns = textSize.isAccessibilitySize && !isWide ? 2 : 3
        let jobs = StartJob.allCases
        ScrollView {
            VStack(alignment: .leading, spacing: isWide ? 20 : 14) {
                VStack(alignment: .leading, spacing: 4) {
                    Text("What would you like to do?")
                        .font(isWide ? .largeTitle.bold() : .title2.bold())
                        .accessibilityAddTraits(.isHeader)
                    if isWide {
                        Text("Everything happens on your device. Nothing is uploaded and no account is needed.")
                            .foregroundStyle(.secondary)
                    }
                }
                Grid(horizontalSpacing: 12, verticalSpacing: 12) {
                    ForEach(Array(stride(from: 0, to: jobs.count, by: columns)), id: \.self) { first in
                        GridRow { ForEach(jobs[first..<min(first + columns, jobs.count)]) { StartTile(job: $0) } }
                    }
                }
                .fixedSize(horizontal: false, vertical: true)
            }
            .padding(.horizontal, 20)
            .padding(.vertical, 12)
            .frame(maxWidth: 760)
            .frame(maxWidth: .infinity, minHeight: area.frame.height)
        }
        .scrollBounceBehavior(.basedOnSize)
        .scrollIndicators(.hidden)
        .frame(width: area.frame.width, height: area.frame.height)
        .position(x: area.frame.midX, y: area.frame.midY)
        .ignoresSafeArea()
    }
}

private enum StartJob: CaseIterable, Identifiable {
    case open, scan, convert, combine, sign, all

    var id: Self { self }

    var title: LocalizedStringKey {
        switch self {
        case .open: "Open"
        case .scan: "Scan"
        case .convert: "Convert"
        case .combine: "Combine"
        case .sign: "Sign"
        case .all: "All Tools"
        }
    }

    var systemImage: String {
        switch self {
        case .open: "folder"
        case .scan: "doc.viewfinder"
        case .convert: StudioTool.convert.systemImage
        case .combine: StudioTool.combine.systemImage
        case .sign: StudioTool.sign.systemImage
        case .all: "square.grid.2x2"
        }
    }

    var color: Color {
        switch self {
        case .open: .blue
        case .scan: .orange
        case .convert: .teal
        case .combine: .indigo
        case .sign: .purple
        case .all: .gray
        }
    }

    @MainActor func start() {
        switch self {
        case .open: LaunchDocuments.openFromFiles()
        // Photos of the pages take the camera's place where there is none.
        case .scan: LaunchDocuments.start(ScanSources.isCameraAvailable ? .scan : .images)
        case .convert: LaunchDocuments.start(.convert)
        case .combine: LaunchDocuments.start(.combine)
        case .sign: LaunchDocuments.start(.sign)
        case .all: ToolGallerySheet.present()
        }
    }
}

private struct StartTile: View {
    let job: StartJob

    var body: some View {
        Button { job.start() } label: {
            VStack(spacing: 8) {
                ToolIcon(systemImage: job.systemImage, color: job.color)
                Text(job.title)
                    .font(.subheadline.weight(.medium))
                    .lineLimit(2)
                    .minimumScaleFactor(0.75)
                    .multilineTextAlignment(.center)
            }
            .padding(.horizontal, 6)
            .padding(.vertical, 16)
            .frame(maxWidth: .infinity, minHeight: 104, maxHeight: .infinity)
            .modifier(ToolSurface())
        }
        .buttonStyle(.plain)
        .accessibilityIdentifier("studio.start.\(job)")
    }
}

/// Every tool, over the start screen.
struct ToolGallerySheet: View {
    let close: ((@MainActor @escaping () -> Void) -> Void)
    @State private var query = ""

    var body: some View {
        NavigationStack {
            ToolGallery(query: query) { tool in close { LaunchDocuments.start(tool) } }
                .background(Color(uiColor: .systemGroupedBackground))
                .navigationTitle("Tools")
                .searchable(text: $query)
                .toolbar {
                    ToolbarItem(placement: .cancellationAction) { Button("Done") { close {} } }
                }
        }
    }

    @MainActor static func present() {
        // Weak, as the view's own closure refers to it and swiping the sheet away never calls that closure.
        weak var host: UIHostingController<ToolGallerySheet>?
        let controller = UIHostingController(rootView: ToolGallerySheet { action in
            host?.dismiss(animated: true) { action() }
        })
        controller.modalPresentationStyle = .pageSheet
        host = controller
        Task { _ = await ScanSources.present(controller) }
    }
}

/// Where the system leaves room above the document browser.
@MainActor @Observable
final class StartArea {
    var frame = CGRect.zero
}

/// Puts the start view between the launch screen's background and the document browser. The launch scene's own
/// accessory views are decoration that never receives touches, and its title and buttons have room for two jobs. If a
/// system release arranges the screen differently, that title and those buttons stay, so the tools remain reachable.
struct StartViewInstaller: UIViewRepresentable {
    let frame: CGRect

    func makeUIView(context: Context) -> StartAnchorView { StartAnchorView() }

    func updateUIView(_ view: StartAnchorView, context: Context) {
        view.area.frame = frame
        view.install()
    }
}

final class StartAnchorView: UIView {
    let area = StartArea()
    private var startView: UIView?

    override func didMoveToWindow() {
        super.didMoveToWindow()
        guard window != nil else { return }
        install()
        Task { [weak self] in
            // The browser joins the screen shortly after its background, and again after each document closes.
            for _ in 0..<40 where self?.window != nil {
                try? await Task.sleep(for: .milliseconds(50))
                self?.install()
            }
        }
    }

    func install() {
        guard window != nil, let launch = documentViewController,
              let browser = launch.launchOptions.browserViewController.viewIfLoaded,
              let (container, ownBranch, browserBranch) = commonContainer(with: browser) else { return }
        // The system puts the browser back underneath the start view when a document closes, which would hide it.
        if let startView, startView.superview === container, let own = container.subviews.firstIndex(of: startView),
           let front = container.subviews.firstIndex(of: browserBranch), own < front { return }
        // A content view rather than a hosting controller, whose parent would have to be the system's own controller.
        let view = startView ?? UIHostingConfiguration { StartView(area: area) }.margins(.all, 0).makeContentView()
        startView = view
        view.backgroundColor = .systemGroupedBackground
        view.frame = container.bounds
        view.autoresizingMask = [.flexibleWidth, .flexibleHeight]
        container.insertSubview(view, belowSubview: browserBranch)
        // The system puts its title and buttons back whenever the launch scene updates, so they stay, covered.
        ownBranch.accessibilityElementsHidden = true
    }

    private var documentViewController: UIDocumentViewController? {
        var responder: UIResponder? = self
        while let current = responder {
            if let controller = current as? UIDocumentViewController { return controller }
            responder = current.next
        }
        return nil
    }

    /// The nearest view holding both this background and the browser, and its subviews they are in.
    private func commonContainer(with browser: UIView) -> (UIView, own: UIView, browser: UIView)? {
        var branch = browser
        while let parent = branch.superview {
            if isDescendant(of: parent), let own = parent.subviews.first(where: isDescendant(of:)) { return (parent, own, branch) }
            branch = parent
        }
        return nil
    }
}
#endif
