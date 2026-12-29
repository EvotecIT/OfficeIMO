import XCTest

/// Drives the iPhone app through its start screen and the system's file picker, as a person does. The development
/// harness opens documents without either, so only these tests cover moving between documents.
/// "Quarterly Sales.xlsx", "Sample Form.pdf", "Travel Guide.pdf", which has several pages, and "Customer Letter.docx", a
/// letter with an author and a comment, must be in
/// On My iPhone ▸ Studio Samples.
@MainActor
final class StudioFlowTests: XCTestCase {
    private let app = XCUIApplication(bundleIdentifier: "com.evotec.officeimo.studio")

    private var isPad: Bool { UIDevice.current.userInterfaceIdiom == .pad }

    override func setUp() async throws {
        continueAfterFailure = false
        refreshSamples()
        app.launchArguments = ["-AppleLanguages", "(en)", "-AppleLocale", "en_US", "-DarkPages", "NO", "-ReadingLayout", "continuous"]
        launch()
    }

    /// iOS adds its file list a few seconds after launch, and a tap made at that moment is lost.
    private func launch() {
        app.launch()
        _ = app.buttons["Search"].firstMatch.waitForExistence(timeout: 20)
        Thread.sleep(forTimeInterval: 1)
    }

    /// Edit as PDF once the converted pages are there. A tap on the dimmed button scrolls the pages to the top.
    private func editAsPDF() -> XCUIElement {
        let edit = app.buttons["Edit as PDF"]
        let isReady = XCTNSPredicateExpectation(predicate: NSPredicate(format: "exists == true AND isEnabled == true"), object: edit)
        XCTAssertEqual(XCTWaiter.wait(for: [isReady], timeout: 30), .completed, app.debugDescription)
        return edit
    }

    func testEditAsPDFOpensTheConvertedDocument() {
        start("open")
        pick("Quarterly Sales, xlsx")
        let edit = editAsPDF()
        // The document opens where an earlier test left it.
        for _ in 0..<2 { app.swipeDown(velocity: .fast) }
        Thread.sleep(forTimeInterval: 1)
        edit.tap()
        XCTAssertTrue(app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch.waitForExistence(timeout: 15), app.debugDescription)
        // The PDF must stay open rather than give way to the viewed document again.
        XCTAssertFalse(edit.waitForExistence(timeout: 4), app.debugDescription)
        XCTAssertTrue(pageInView.hasPrefix("Page 1 "), "The PDF opens at \(pageInView), not at the start as the document did.")
        snap("edited")
    }

    func testRecentFilesReturnAfterADocumentCloses() throws {
        try XCTSkipIf(isPad, "iPad shows the start view beside the recent files, so it can't cover them.")
        XCTAssertTrue(app.tabBars.buttons["Recents"].firstMatch.waitForExistence(timeout: 30))
        start("open")
        pick("Quarterly Sales, xlsx")
        XCTAssertTrue(app.buttons["Edit as PDF"].waitForExistence(timeout: 30), app.debugDescription)
        app.navigationBars.buttons["Back"].firstMatch.tap()
        checkRecentFiles("recents")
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
        // The recovery copy is written before the change can be undone.
        app.segmentedControls[StudioAccessibilityID.taskPicker].firstMatch.buttons["Pages"].tap()
        let undo = app.navigationBars.buttons["Undo"].firstMatch
        XCTAssertTrue(undo.waitForExistence(timeout: 20), app.debugDescription)
        expectation(for: NSPredicate(format: "isEnabled == true"), evaluatedWith: undo)
        waitForExpectations(timeout: 60)
        app.terminate()
        launch()

        openTool("fillForm")
        pick("Sample Form, pdf", discardsRecovery: false)
        let discard = app.buttons["Discard Recovery Copy"].firstMatch
        XCTAssertTrue(discard.waitForExistence(timeout: 15), app.debugDescription)
        tapAway(discard)
        let field = app.buttons["Reviewer"].firstMatch
        XCTAssertTrue(field.waitForExistence(timeout: 20), app.debugDescription)
        field.coordinate(withNormalizedOffset: CGVector(dx: 0.5, dy: 0.5)).tap()
        XCTAssertTrue(app.textFields["Reviewer"].waitForExistence(timeout: 10), app.debugDescription)
        snap("form-after-recovery")
    }

    /// Leaving a tool, before or after its document opened, leads back to the list of tools where it was left.
    func testLeavingAToolLeadsBackToTheTools() {
        let tool = app.buttons["studio.tool.flatten"].firstMatch
        openTool("flatten")
        pick("Sample Form, pdf")
        let sheet = app.navigationBars["Flatten"].firstMatch
        XCTAssertTrue(sheet.waitForExistence(timeout: 20), app.debugDescription)
        sheet.buttons["Cancel"].firstMatch.tap()
        XCTAssertTrue(sheet.waitForNonExistence(timeout: 10), app.debugDescription)
        app.navigationBars.buttons["Back"].firstMatch.tap()
        XCTAssertTrue(tool.waitForExistence(timeout: 15), app.debugDescription)
        XCTAssertTrue(tool.isHittable, "The list of tools started again from the top.")
        snap("tools-again")
    }

    func testPDFMadeFromADocumentLeadsBackToIt() {
        start("open")
        pick("Quarterly Sales, xlsx")
        let edit = editAsPDF()
        // The document stays in sight until the PDF is there, and the other way round.
        let handover = app.descendants(matching: .any)[StudioAccessibilityID.handover].firstMatch
        edit.tap()
        XCTAssertTrue(handover.waitForExistence(timeout: 5), app.debugDescription)
        let pages = app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch
        XCTAssertTrue(pages.waitForExistence(timeout: 15), app.debugDescription)
        XCTAssertTrue(handover.waitForNonExistence(timeout: 10), app.debugDescription)
        app.navigationBars.buttons["Back"].firstMatch.tap()
        XCTAssertTrue(handover.waitForExistence(timeout: 5), app.debugDescription)
        XCTAssertTrue(edit.waitForExistence(timeout: 30), app.debugDescription)
        XCTAssertTrue(handover.waitForNonExistence(timeout: 10), app.debugDescription)
        snap("document-again")
        // From there, Back leads to the start screen.
        app.navigationBars.buttons["Back"].firstMatch.tap()
        XCTAssertTrue(app.buttons["studio.start.open"].waitForExistence(timeout: 15), app.debugDescription)
        XCTAssertFalse(edit.waitForExistence(timeout: 4), app.debugDescription)
    }

    /// The page in view stays after the Pages task and when the document is opened again.
    func testPageInViewIsKept() {
        start("open")
        pick("Travel Guide, pdf")
        let pages = app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch
        XCTAssertTrue(pages.waitForExistence(timeout: 20), app.debugDescription)
        leaveTheFirstPage()
        let left = pageInView
        XCTAssertNotEqual(left, "", app.debugDescription)
        XCTAssertFalse(left.hasPrefix("Page 1 "), left)
        snap("left")

        let task = app.segmentedControls[StudioAccessibilityID.taskPicker].firstMatch
        task.buttons["Pages"].tap()
        Thread.sleep(forTimeInterval: 1)
        task.buttons["Read"].tap()
        Thread.sleep(forTimeInterval: 1)
        XCTAssertEqual(pageInView, left)
        snap("after-pages")

        app.navigationBars.buttons["Back"].firstMatch.tap()
        start("open")
        pick("Travel Guide, pdf")
        XCTAssertTrue(pages.waitForExistence(timeout: 20), app.debugDescription)
        Thread.sleep(forTimeInterval: 1)
        XCTAssertEqual(pageInView, left)
        snap("opened-again")
    }

    /// A viewed document opens again where it was left, and its PDF starts there too.
    func testPlaceInAViewedDocumentIsKept() {
        start("open")
        pick("Quarterly Sales, xlsx")
        let pages = app.descendants(matching: .any)[StudioAccessibilityID.viewerPages].firstMatch
        _ = editAsPDF()
        app.coordinate(withNormalizedOffset: CGVector(dx: 0.5, dy: 0.6))
            .press(forDuration: 0.05, thenDragTo: app.coordinate(withNormalizedOffset: CGVector(dx: 0.5, dy: 0.45)), withVelocity: .slow, thenHoldForDuration: 0.5)
        Thread.sleep(forTimeInterval: 1.5)
        let left = pages.screenshot().pngRepresentation
        snap("viewer-left")
        for _ in 0..<2 {
            app.navigationBars.buttons["Back"].firstMatch.tap()
            start("open")
            pick("Quarterly Sales, xlsx")
            _ = editAsPDF()
            Thread.sleep(forTimeInterval: 1.5)
        }
        snap("viewer-again")
        XCTAssertEqual(pages.screenshot().pngRepresentation, left, "The document is not where it was left.")

        for _ in 0..<2 { app.swipeUp() }
        Thread.sleep(forTimeInterval: 1.5)
        editAsPDF().tap()
        XCTAssertTrue(app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch.waitForExistence(timeout: 15), app.debugDescription)
        Thread.sleep(forTimeInterval: 1.5)
        XCTAssertTrue(pageInView.hasPrefix("Page 2 "), "The PDF opens at \(pageInView), not at the end as the document did.")
        snap("viewer-edited")
    }

    /// Opens the reading menu and chooses one of its commands.
    private func read(_ command: String) {
        app.buttons[StudioAccessibilityID.readingLayout].firstMatch.tap()
        let item = app.buttons[command].firstMatch
        XCTAssertTrue(item.waitForExistence(timeout: 10), app.debugDescription)
        item.tap()
        Thread.sleep(forTimeInterval: 1.5)
    }

    /// The share of the middle of the screen that is dark, from its pixels.
    private var darkness: Double {
        guard let image = XCUIScreen.main.screenshot().image.cgImage,
              let context = CGContext(data: nil, width: 40, height: 40, bitsPerComponent: 8, bytesPerRow: 40, space: CGColorSpaceCreateDeviceGray(),
                                      bitmapInfo: CGImageAlphaInfo.none.rawValue) else { return -1 }
        let area = CGRect(x: image.width / 4, y: image.height * 3 / 10, width: image.width / 2, height: image.height * 4 / 10)
        guard let middle = image.cropping(to: area) else { return -1 }
        context.draw(middle, in: CGRect(x: 0, y: 0, width: 40, height: 40))
        let pixels = UnsafeRawBufferPointer(start: context.data, count: 1600)
        return Double(pixels.filter { $0 < 100 }.count) / 1600
    }

    func testDarkPagesAreForReadingOnly() {
        start("open")
        pick("Sample Form, pdf")
        let pages = app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch
        XCTAssertTrue(pages.waitForExistence(timeout: 20), app.debugDescription)
        Thread.sleep(forTimeInterval: 2)
        XCTAssertLessThan(darkness, 0.4)
        read("Dark Pages")
        snap("dark-pages")
        XCTAssertGreaterThan(darkness, 0.6)
        let task = app.segmentedControls[StudioAccessibilityID.taskPicker].firstMatch
        task.buttons["Markup"].tap()
        Thread.sleep(forTimeInterval: 2)
        snap("markup-keeps-colours")
        XCTAssertLessThan(darkness, 0.4)
        task.buttons["Read"].tap()
        Thread.sleep(forTimeInterval: 2)
        XCTAssertGreaterThan(darkness, 0.6)
        read("Dark Pages")
        XCTAssertLessThan(darkness, 0.4)
    }

    func testATapHidesAndShowsTheBars() {
        start("open")
        pick("Travel Guide, pdf")
        let pages = app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch
        XCTAssertTrue(pages.waitForExistence(timeout: 20), app.debugDescription)
        Thread.sleep(forTimeInterval: 2)
        let back = app.navigationBars.buttons["Back"].firstMatch
        let task = app.segmentedControls[StudioAccessibilityID.taskPicker].firstMatch
        let middle = app.coordinate(withNormalizedOffset: CGVector(dx: 0.5, dy: 0.5))
        leaveTheFirstPage()
        snap("bars-before")
        middle.tap()
        Thread.sleep(forTimeInterval: 1.5)
        snap("bars-hidden")
        XCTAssertFalse(task.exists, app.debugDescription)
        XCTAssertFalse(back.exists && back.isHittable, app.debugDescription)
        middle.tap()
        Thread.sleep(forTimeInterval: 1.5)
        snap("bars-shown")
        XCTAssertTrue(task.exists, app.debugDescription)
        back.tap()
        XCTAssertTrue(app.buttons["studio.start.open"].firstMatch.waitForExistence(timeout: 20), app.debugDescription)
    }

    func testTextModeKeepsThePage() {
        start("open")
        pick("Travel Guide, pdf")
        let pages = app.descendants(matching: .any)[StudioAccessibilityID.pages].firstMatch
        XCTAssertTrue(pages.waitForExistence(timeout: 20), app.debugDescription)
        leaveTheFirstPage()
        let left = pageInView
        XCTAssertFalse(left.hasPrefix("Page 1 "), left)
        read("Text Mode")
        let text = app.descendants(matching: .any)[StudioAccessibilityID.textMode].firstMatch
        XCTAssertTrue(text.waitForExistence(timeout: 20), app.debugDescription)
        Thread.sleep(forTimeInterval: 2)
        snap("text-mode")
        XCTAssertGreaterThan(text.staticTexts.count, 1, app.debugDescription)
        XCTAssertEqual(pageInView, left)
        app.swipeDown(velocity: .fast)
        app.swipeDown(velocity: .fast)
        app.swipeDown(velocity: .fast)
        Thread.sleep(forTimeInterval: 2)
        snap("text-mode-start")
        XCTAssertTrue(pageInView.hasPrefix("Page 1 "), pageInView)
        read("Text Mode")
        Thread.sleep(forTimeInterval: 1)
        snap("pages-again")
        XCTAssertFalse(text.exists, app.debugDescription)
        XCTAssertTrue(pageInView.hasPrefix("Page 1 "), pageInView)
    }

    /// Scrolls on until another page is in view, which takes more swipes on a large screen.
    private func leaveTheFirstPage() {
        Thread.sleep(forTimeInterval: 1)
        for _ in 0..<6 where pageInView.hasPrefix("Page 1 ") {
            app.swipeUp()
            Thread.sleep(forTimeInterval: 2)
        }
    }

    private var pageInView: String {
        // The thumbnails beside the page on iPad have such labels too.
        app.descendants(matching: .any).matching(NSPredicate(format: "identifier IN %@ AND label BEGINSWITH 'Page '",
                                                             [StudioAccessibilityID.pages, StudioAccessibilityID.textMode])).firstMatch.label
    }

    /// Closing a document with the drawing tools or the keyboard open must leave the start screen complete.
    func testRecentFilesReturnAfterTyping() throws {
        try XCTSkipIf(isPad, "iPad shows the start view beside the recent files, so it can't cover them.")
        openTool("fillForm")
        pick("Sample Form, pdf")
        let field = app.buttons["Reviewer"].firstMatch
        XCTAssertTrue(field.waitForExistence(timeout: 20), app.debugDescription)
        field.coordinate(withNormalizedOffset: CGVector(dx: 0.5, dy: 0.5)).tap()
        XCTAssertTrue(app.textFields["Reviewer"].waitForExistence(timeout: 10), app.debugDescription)
        app.navigationBars.buttons["Back"].firstMatch.tap()
        let done = app.buttons["Done"].firstMatch
        if done.waitForExistence(timeout: 10) { done.tap() }
        checkRecentFiles("recents-after-typing")
    }

    func testBackLeavesMarkupBeforeTheDocument() throws {
        try XCTSkipIf(isPad, "iPad shows the start view beside the recent files, so it can't cover them.")
        start("open")
        pick("Travel Guide, pdf")
        let task = app.segmentedControls[StudioAccessibilityID.taskPicker].firstMatch
        XCTAssertTrue(task.waitForExistence(timeout: 20), app.debugDescription)
        task.buttons["Markup"].tap()
        Thread.sleep(forTimeInterval: 2)
        XCTAssertTrue(task.exists, "Markup hides the way back to reading.")
        snap("markup")
        // Back leads from Markup and Pages to reading, and from there out of the document.
        let back = app.navigationBars["Travel Guide"].buttons["Back"].firstMatch
        XCTAssertEqual(app.navigationBars["Travel Guide"].buttons.matching(identifier: "Back").count, 1, app.debugDescription)
        for name in ["Markup", "Pages"] {
            task.buttons[name].tap()
            back.tap()
            XCTAssertTrue(task.buttons["Read"].waitForExistence(timeout: 5), app.debugDescription)
            Thread.sleep(forTimeInterval: 1)
            XCTAssertTrue(task.buttons["Read"].isSelected, app.debugDescription)
        }
        snap("read-again")
        back.tap()
        XCTAssertTrue(task.waitForNonExistence(timeout: 10), "Back does not close the document.")
        checkRecentFiles("recents-after-markup")
    }

    func testDrawingIsSavedWhenBackClosesTheDocument() throws {
        guard let folder = ProcessInfo.processInfo.environment["STUDIO_SAMPLES_FOLDER"] else {
            throw XCTSkip("STUDIO_SAMPLES_FOLDER names the folder with the samples, to compare the saved file.")
        }
        let file = URL(fileURLWithPath: "\(folder)/Travel Guide.pdf")
        let before = try Data(contentsOf: file)
        start("open")
        pick("Travel Guide, pdf")
        let task = app.segmentedControls[StudioAccessibilityID.taskPicker].firstMatch
        XCTAssertTrue(task.waitForExistence(timeout: 20), app.debugDescription)
        task.buttons["Markup"].tap()
        Thread.sleep(forTimeInterval: 2)
        app.coordinate(withNormalizedOffset: CGVector(dx: 0.4, dy: 0.45))
            .press(forDuration: 0.1, thenDragTo: app.coordinate(withNormalizedOffset: CGVector(dx: 0.6, dy: 0.55)))
        snap("drawn")
        let undo = app.buttons["Undo"].firstMatch
        let canUndo = XCTNSPredicateExpectation(predicate: NSPredicate(format: "isEnabled == true"), object: undo)
        XCTAssertEqual(XCTWaiter().wait(for: [canUndo], timeout: 5), .completed, "A stroke cannot be undone.")
        let back = app.navigationBars["Travel Guide"].buttons["Back"].firstMatch
        back.tap()
        Thread.sleep(forTimeInterval: 1)
        back.tap()
        XCTAssertTrue(task.waitForNonExistence(timeout: 10), "Back does not close the document.")
        let saved = XCTNSPredicateExpectation(predicate: NSPredicate { _, _ in (try? Data(contentsOf: file)).map { $0 != before } ?? false }, object: nil)
        XCTAssertEqual(XCTWaiter().wait(for: [saved], timeout: 10), .completed, "The drawing was not saved.")
        start("open")
        pick("Travel Guide, pdf")
        XCTAssertTrue(task.waitForExistence(timeout: 20), app.debugDescription)
        Thread.sleep(forTimeInterval: 2)
        snap("drawing-saved")
    }

    private func checkRecentFiles(_ name: String) {
        Thread.sleep(forTimeInterval: 4)
        snap(name)
        // A covered button still counts as one that can be tapped, so only what the tap does tells.
        app.buttons["Search"].firstMatch.tap()
        XCTAssertTrue(app.searchFields.firstMatch.waitForExistence(timeout: 5), "The start view covers the recent files.")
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
                    if discardsRecovery, discard.waitForExistence(timeout: 3) { tapAway(discard) }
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

    /// Taps the button of a question until the question is gone, as a tap is lost while it is still moving in.
    private func tapAway(_ button: XCUIElement) {
        for _ in 0..<3 where button.exists {
            button.tap()
            _ = button.waitForNonExistence(timeout: 3)
        }
    }

    private func snap(_ name: String) {
        let shot = XCTAttachment(screenshot: app.screenshot())
        shot.name = name
        shot.lifetime = .keepAlways
        add(shot)
    }
}
