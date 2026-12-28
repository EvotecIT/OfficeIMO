#if os(iOS)
import SwiftUI
import UIKit

/// Makes the document's own Back button lead from Markup or Pages to reading first, and closes the document from there.
/// The system's document controller owns the button, which SwiftUI can neither hide nor replace.
struct BackToReading: UIViewRepresentable {
    let isActive: Bool
    let action: () -> Void
    let willClose: () -> Void
    @Environment(\.dismiss) private var dismiss

    func makeUIView(context: Context) -> BackAnchorView { BackAnchorView() }

    func updateUIView(_ view: BackAnchorView, context: Context) {
        view.isActive = isActive
        view.toReading = action
        view.close = {
            willClose()
            dismiss()
        }
        view.apply()
    }
}

final class BackAnchorView: UIView {
    var isActive = false
    var toReading: () -> Void = {}
    var close: () -> Void = {}
    /// Stays on the button: the system's own action no longer closes the document when it is put back.
    private lazy var back = UIAction { [weak self] _ in
        guard let self else { return }
        if isActive { toReading() } else { close() }
    }

    override func didMoveToWindow() {
        super.didMoveToWindow()
        apply()
    }

    func apply() {
        take()
        // The system sets its action again when the toolbar changes with the task.
        Task { [weak self] in
            try? await Task.sleep(for: .milliseconds(100))
            self?.take()
        }
    }

    private func take() {
        guard window != nil, let item = documentItem, item.backAction !== back else { return }
        item.backAction = back
    }

    private var documentItem: UINavigationItem? {
        var responder: UIResponder? = self
        while let current = responder {
            if let controller = current as? UIDocumentViewController { return controller.navigationItem }
            responder = current.next
        }
        return nil
    }
}
#endif
