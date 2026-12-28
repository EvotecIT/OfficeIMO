#if os(iOS)
import UIKit

/// Keeps the last document in sight while iOS closes it and opens the next one, as from a Word file to its PDF and back.
/// iOS opens a document only from the start screen, which would otherwise show in between.
@MainActor
enum DocumentHandover {
    private static var cover: UIWindow?
    private static var ending: Task<Void, Never>?

    /// Puts a picture of the screen in front of it, until the next document shows or a few seconds have passed.
    static func begin() {
        guard cover == nil, let scene = UIApplication.shared.connectedScenes.compactMap({ $0 as? UIWindowScene })
                .first(where: { $0.activationState == .foregroundActive }),
              let window = scene.keyWindow, let picture = window.snapshotView(afterScreenUpdates: false) else { return }
        let front = UIWindow(windowScene: scene)
        front.windowLevel = .normal + 1
        front.rootViewController = UIViewController()
        front.rootViewController?.view.addSubview(picture)
        front.rootViewController?.view.accessibilityIdentifier = StudioAccessibilityID.handover
        picture.accessibilityElementsHidden = true
        front.accessibilityViewIsModal = true
        let progress = UIActivityIndicatorView(style: .large)
        progress.center = CGPoint(x: picture.bounds.midX, y: picture.bounds.midY)
        progress.alpha = 0
        progress.startAnimating()
        front.rootViewController?.view.addSubview(progress)
        // Only a slow handover needs a sign that something is happening.
        UIView.animate(withDuration: 0.3, delay: 1.2) { progress.alpha = 1 }
        front.isHidden = false
        cover = front
        end(after: .seconds(5))
    }

    /// Shows the next document, once iOS has faded it in over the start screen.
    static func end(after delay: Duration = .milliseconds(650)) {
        guard cover != nil else { return }
        ending?.cancel()
        ending = Task {
            try? await Task.sleep(for: delay)
            guard !Task.isCancelled, let last = cover else { return }
            cover = nil
            // A tap made now is meant for the next document.
            last.isUserInteractionEnabled = false
            UIView.animate(withDuration: 0.2) { last.alpha = 0 } completion: { _ in last.isHidden = true }
        }
    }
}
#endif
