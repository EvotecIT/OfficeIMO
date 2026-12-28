import XCTest

/// Drives the iPhone app through its start screen and the system's file picker, as a person does. The development
/// harness opens documents without either, so only these tests cover moving between documents.
/// "Quarterly Sales.xlsx", "Sample Form.pdf" and "Customer Letter.docx", a letter with an author and a comment, must be in
/// On My iPhone ▸ Studio Samples.
@MainActor
final class StudioFlowTests: XCTestCase {
    private let app = XCUIApplication(bundleIdentifier: "com.evotec.officeimo.studio")

    private var isPad: Bool { UIDevice.current.userInterfaceIdiom == .pad }

    override func setUp() async throws {
        continueAfterFailure = false
        refreshSamples()
        app.launchArguments = ["-AppleLanguages", "(en)", "-AppleLocale", "en_US"]
        launch()
    }

    /// iOS adds its file list a few seconds after launch, and a tap made at that moment is lost.
    private func launch() {
        app.launch()
        _ = app.buttons["Search"].firstMatch.waitForExistence(timeout: 20)
        Thread.sleep(forTimeInterval: 1)
    }

    func testEditAsPDFOpensTheConvertedDocument() {
        start("open")
        pick("Quarterly Sales, xlsx")
        let edit = app.buttons["Edit as PDF"]
        XCTAssertTrue(edit.waitForExistence(timeout: 30), app.debugDescription)
        edit.tap()
        XCTAssertTrue(app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch.waitForExistence(timeout: 15), app.debugDescription)
        // The PDF must stay open rather than give way to the viewed document again.
        XCTAssertFalse(edit.waitForExistence(timeout: 4), app.debugDescription)
        snap("edited")
    }

    func testRecentFilesReturnAfterADocumentCloses() throws {
        try XCTSkipIf(isPad, "iPad shows the start view beside the recent files, so it can't cover them.")
        XCTAssertTrue(app.tabBars.buttons["Recents"].firstMatch.waitForExistence(timeout: 30))
        start("open")
        pick("Quarterly Sales, xlsx")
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
        pick("Quarterly Sales, xlsx")
        XCTAssertTrue(app.buttons["Edit as PDF"].waitForExistence(timeout: 30), app.debugDescription)
        app.navigationBars.buttons["Back"].firstMatch.tap()
        start("open")
        pick("Sample Form, pdf")
        XCTAssertTrue(app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch.waitForExistence(timeout: 15), app.debugDescription)
        snap("form")
    }

    func testCleanBeforeSharingSavesACopyWithoutTheAuthor() {
        openTool("cleanForSharing")
        pick("Customer Letter, docx")
        let clean = app.buttons[StudioAccessibilityID.cleanStart].firstMatch
        XCTAssertTrue(clean.waitForExistence(timeout: 30), app.debugDescription)
        XCTAssertEqual(app.switches["studio.clean.properties"].firstMatch.value as? String, "1", app.debugDescription)
        snap("found")
        clean.tap()
        let save = app.buttons[StudioAccessibilityID.cleanSave].firstMatch
        XCTAssertTrue(save.waitForExistence(timeout: 30), app.debugDescription)
        XCTAssertTrue(app.staticTexts["Document Properties"].exists, app.debugDescription)
        snap("cleaned")
        save.tap()
        // The system save sheet names its button Save or Move, depending on the iOS version.
        let confirm = app.buttons.matching(NSPredicate(format: "label IN {'Save', 'Move'}")).firstMatch
        XCTAssertTrue(confirm.waitForExistence(timeout: 15), app.debugDescription)
        snap("saving")
        confirm.tap()
        XCTAssertTrue(app.staticTexts["Saved"].waitForExistence(timeout: 15), app.debugDescription)
        snap("saved")
    }

    /// Discarding a recovery copy keeps the document's revision, and its form fields must still be read.
    func testFormFillsAfterARecoveryCopyIsDiscarded() {
        openTool("flatten")
        pick("Sample Form, pdf")
        let flatten = app.navigationBars["Flatten"].buttons["Flatten"].firstMatch
        XCTAssertTrue(flatten.waitForExistence(timeout: 20), app.debugDescription)
        flatten.tap()
        XCTAssertTrue(flatten.waitForNonExistence(timeout: 20), app.debugDescription)
        // The recovery copy is written shortly after the change.
        Thread.sleep(forTimeInterval: 5)
        app.terminate()
        launch()

        openTool("fillForm")
        pick("Sample Form, pdf", discardsRecovery: false)
        let discard = app.buttons["Discard Recovery Copy"].firstMatch
        XCTAssertTrue(discard.waitForExistence(timeout: 15), app.debugDescription)
        discard.tap()
        let field = app.buttons["Reviewer"].firstMatch
        XCTAssertTrue(field.waitForExistence(timeout: 20), app.debugDescription)
        field.coordinate(withNormalizedOffset: CGVector(dx: 0.5, dy: 0.5)).tap()
        XCTAssertTrue(app.textFields["Reviewer"].waitForExistence(timeout: 10), app.debugDescription)
        snap("form-after-recovery")
    }

    /// Starts with new copies of the samples: a simulator kept on another volume can't pick a PDF again once it was edited.
    private func refreshSamples() {
        let environment = ProcessInfo.processInfo.environment
        guard let from = environment["STUDIO_SAMPLES"], let to = environment["STUDIO_SAMPLES_FOLDER"] else { return }
        // With an earlier copy in place, saving asks whether to replace it.
        try? FileManager.default.removeItem(atPath: "\(to)/Customer Letter (clean).docx")
        for name in (try? FileManager.default.contentsOfDirectory(atPath: from)) ?? [] {
            try? FileManager.default.removeItem(atPath: "\(to)/\(name)")
            do { try FileManager.default.copyItem(atPath: "\(from)/\(name)", toPath: "\(to)/\(name)") } catch { XCTFail("\(error)") }
        }
    }

    private func openTool(_ tool: String) {
        let row = app.buttons["studio.tool.\(tool)"].firstMatch
        let first = app.buttons["studio.tool.convert"].firstMatch
        start("all")
        if !first.waitForExistence(timeout: 6) { start("all") }
        XCTAssertTrue(first.waitForExistence(timeout: 10), app.debugDescription)
        // The search field floats over the last rows, so a row has to be clear of it.
        let limit = app.frame.maxY - 130
        for _ in 0..<10 where !(row.exists && row.isHittable && row.frame.maxY < limit) { app.swipeUp(velocity: .slow) }
        XCTAssertTrue(row.exists, app.debugDescription)
        row.tap()
    }

    private func start(_ job: String) {
        let button = app.buttons["studio.start.\(job)"]
        XCTAssertTrue(button.waitForExistence(timeout: 30), app.debugDescription)
        button.tap()
    }

    /// Picks a file from On My iPhone ▸ Studio Samples in the system's file picker, which can open on another folder.
    /// The name includes the type as the picker reads it, such as "Quarterly Sales, xlsx", as the folder with converted
    /// files can hold a PDF of the same name.
    private func pick(_ name: String, discardsRecovery: Bool = true) {
        let folder = app.cells.matching(NSPredicate(format: "label BEGINSWITH 'Studio Samples'")).firstMatch
        let file = app.cells.matching(NSPredicate(format: "label BEGINSWITH %@", name + ",")).firstMatch
        let browse = app.tabBars.buttons["Browse"].firstMatch
        let local = app.cells.matching(NSPredicate(format: "label BEGINSWITH 'On My iP'")).firstMatch
        let back = app.buttons["Back"].firstMatch
        for _ in 0..<8 {
            // iPad can show the folder beside its files.
            if isPad || !folder.exists, file.waitForExistence(timeout: 2) {
                file.tap()
                // A tap is lost while the picker is still moving in.
                if file.waitForNonExistence(timeout: 3) {
                    // A test that ended with unsaved changes leaves a recovery copy, and the tool opens after the choice.
                    let discard = app.buttons["Discard Recovery Copy"].firstMatch
                    if discardsRecovery, discard.waitForExistence(timeout: 3) { discard.tap() }
                    return
                }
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
