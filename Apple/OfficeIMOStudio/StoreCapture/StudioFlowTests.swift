import XCTest

/// Drives the iPhone app through its start screen and the system's file picker, as a person does. The development
/// harness opens documents without either, so only these tests cover moving between documents.
/// "Quarterly Sales.xlsx" must be in On My iPhone ▸ Studio Samples.
@MainActor
final class StudioFlowTests: XCTestCase {
    private let app = XCUIApplication(bundleIdentifier: "com.evotec.officeimo.studio")

    override func setUp() async throws {
        continueAfterFailure = false
        app.launchArguments = ["-AppleLanguages", "(en)", "-AppleLocale", "en_US"]
        app.launch()
    }

    func testEditAsPDFOpensTheConvertedDocument() {
        start("open")
        pick("Quarterly Sales")
        let edit = app.buttons["Edit as PDF"]
        XCTAssertTrue(edit.waitForExistence(timeout: 30), app.debugDescription)
        edit.tap()
        XCTAssertTrue(app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch.waitForExistence(timeout: 15), app.debugDescription)
        // The PDF must stay open rather than give way to the viewed document again.
        XCTAssertFalse(edit.waitForExistence(timeout: 4), app.debugDescription)
        snap("edited")
    }

    func testRecentFilesReturnAfterADocumentCloses() {
        XCTAssertTrue(app.tabBars.buttons["Recents"].firstMatch.waitForExistence(timeout: 30))
        start("open")
        pick("Quarterly Sales")
        XCTAssertTrue(app.buttons["Edit as PDF"].waitForExistence(timeout: 30), app.debugDescription)
        app.navigationBars.buttons["Back"].firstMatch.tap()
        let search = app.buttons["Search"].firstMatch
        XCTAssertTrue(search.waitForExistence(timeout: 15), app.debugDescription)
        let shown = XCTNSPredicateExpectation(predicate: NSPredicate { _, _ in search.isHittable }, object: nil)
        XCTAssertEqual(XCTWaiter().wait(for: [shown], timeout: 5), .completed, "The start view covers the recent files.")
        snap("recents")
    }

    func testPDFOpensAfterAnOfficeDocument() {
        start("open")
        pick("Quarterly Sales")
        XCTAssertTrue(app.buttons["Edit as PDF"].waitForExistence(timeout: 30), app.debugDescription)
        app.navigationBars.buttons["Back"].firstMatch.tap()
        start("open")
        pick("Sample Form")
        XCTAssertTrue(app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch.waitForExistence(timeout: 15), app.debugDescription)
        snap("form")
    }

    private func start(_ job: String) {
        let button = app.buttons["studio.start.\(job)"]
        XCTAssertTrue(button.waitForExistence(timeout: 30), app.debugDescription)
        button.tap()
    }

    /// Picks a file from On My iPhone ▸ Studio Samples in the system's file picker, which can open on another folder.
    private func pick(_ name: String) {
        let folder = app.cells.matching(NSPredicate(format: "label BEGINSWITH 'Studio Samples'")).firstMatch
        let file = app.cells.matching(NSPredicate(format: "label BEGINSWITH %@", name + ",")).firstMatch
        let browse = app.tabBars.buttons["Browse"].firstMatch
        let local = app.cells.matching(NSPredicate(format: "label BEGINSWITH 'On My iPhone'")).firstMatch
        let back = app.buttons["Back"].firstMatch
        for _ in 0..<8 {
            if !folder.exists, file.waitForExistence(timeout: 2) {
                file.tap()
                // A tap is lost while the picker is still moving in.
                if file.waitForNonExistence(timeout: 3) { return }
                continue
            }
            if folder.exists { folder.tap() }
            else if local.exists { local.tap() }
            else if browse.exists, !browse.isSelected { browse.tap() }
            else if back.exists, back.isEnabled { back.tap() }
            _ = folder.waitForExistence(timeout: 1.5)
        }
        XCTFail("The picker did not show \(name). \(app.debugDescription)")
    }

    private func snap(_ name: String) {
        let shot = XCTAttachment(screenshot: app.screenshot())
        shot.name = name
        shot.lifetime = .keepAlways
        add(shot)
    }
}
