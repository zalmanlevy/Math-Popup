import UIKit
import WebKit
import Capacitor

// In-app Capacitor plugin exposing whether the app currently runs as a
// resizable window (iPadOS 26 windowing / Stage Manager) rather than
// fullscreen. The web layer uses it to keep the title bar clear of the
// window's traffic-light controls and the footer clear of the rounded corners
// and resize grip — regions iPadOS does not (reliably) report through the
// webview's safe-area insets.
@objc(WindowStatePlugin)
public class WindowStatePlugin: CAPPlugin, CAPBridgedPlugin {
    public let identifier = "WindowStatePlugin"
    public let jsName = "WindowState"
    public let pluginMethods: [CAPPluginMethod] = [
        CAPPluginMethod(name: "get", returnType: CAPPluginReturnPromise)
    ]

    fileprivate var windowed = false

    // Called by the web layer on every page load (the settings/help pages are
    // separate documents, so each one pulls the current state on startup).
    @objc func get(_ call: CAPPluginCall) {
        call.resolve(["windowed": windowed])
    }

    fileprivate func push(_ value: Bool) {
        windowed = value
        notifyListeners("windowedchange", data: ["windowed": value])
    }
}

class AppViewController: CAPBridgeViewController {
    private let windowState = WindowStatePlugin()
    private var lastWindowed: Bool?
    private var lastShortcutsReload = Date.distantPast

    override open func capacitorDidLoad() {
        bridge?.registerPluginInstance(windowState)

        // iPad only (iPhones have no shortcuts bar): drop the iPadOS shortcuts
        // bar's buttons — the A/B/I/U text-formatting cluster (rich-text tools
        // that would inject markup into the plain math editor) and WebKit's
        // ^/v previous/next-field arrows. With no buttons left the bar only
        // appears for autocorrect suggestions (ABC mode), which stay on.
        if UIDevice.current.userInterfaceIdiom == .pad {
            clearShortcutsBar(reloadIfChanged: false)
            for name in [UIResponder.keyboardWillShowNotification, UIResponder.keyboardDidShowNotification] {
                NotificationCenter.default.addObserver(self, selector: #selector(keyboardShown), name: name, object: nil)
            }
        }
    }

    // WebKit appends its arrow group to the web view's assistant item the first
    // time an element gains focus, so clearing once at load isn't enough —
    // re-clear whenever the keyboard (or, with a hardware keyboard, the bar
    // itself) shows. Deferred past UIKit's own handling of the notification.
    @objc private func keyboardShown() {
        DispatchQueue.main.async { [weak self] in
            self?.clearShortcutsBar(reloadIfChanged: true)
        }
    }

    private func clearShortcutsBar(reloadIfChanged: Bool) {
        guard let webView = webView else { return }
        let item = webView.inputAssistantItem
        guard !item.leadingBarButtonGroups.isEmpty || !item.trailingBarButtonGroups.isEmpty else { return }
        item.leadingBarButtonGroups = []
        item.trailingBarButtonGroups = []
        // The bar may already be on screen with the old buttons: have the
        // focused text view re-read it. Runs at most once per new set of
        // groups — the next notification finds them empty and returns above
        // (and the 1s throttle guards against anything refilling them on
        // reload, which would otherwise loop).
        let now = Date()
        if reloadIfChanged, now.timeIntervalSince(lastShortcutsReload) > 1,
           let responder = firstResponder(in: webView) {
            lastShortcutsReload = now
            responder.reloadInputViews()
        }
    }

    private func firstResponder(in view: UIView) -> UIView? {
        if view.isFirstResponder { return view }
        for subview in view.subviews {
            if let responder = firstResponder(in: subview) { return responder }
        }
        return nil
    }

    override func viewDidLayoutSubviews() {
        super.viewDidLayoutSubviews()
        syncWindowedState()
    }

    override func viewSafeAreaInsetsDidChange() {
        super.viewSafeAreaInsetsDidChange()
        syncWindowedState()
    }

    // Windowed = the app's window is meaningfully smaller than its screen.
    // Fullscreen iPad and all iPhones compare equal (the keyboard resizes the
    // webview, not the window, so it never affects this).
    private func syncWindowedState() {
        guard let window = view.window, let screen = window.windowScene?.screen else { return }
        let wb = window.bounds.size
        let sb = screen.bounds.size
        let windowed = (sb.width - wb.width) > 1 || (sb.height - wb.height) > 1
        if windowed != lastWindowed {
            lastWindowed = windowed
            windowState.push(windowed)
        }
    }
}
