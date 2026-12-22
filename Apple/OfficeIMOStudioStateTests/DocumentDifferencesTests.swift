import Foundation
import XCTest
@testable import OfficeIMOStudioState

final class DocumentDifferencesTests: XCTestCase {
    private func comparison() throws -> DocumentComparison {
        try JSONDecoder().decode(DocumentComparison.self, from: Data("""
        {"abiVersion":4,"revision":0,"otherRevision":0,"isTextComplete":true,"differences":[
          {"kind":"textChanged","page":1,"otherPage":1,"areas":[{"x":1,"y":2,"width":3,"height":4}],"otherAreas":[],"text":"thirty","otherText":"sixty"},
          {"kind":"pageAdded","page":null,"otherPage":2,"areas":[],"otherAreas":[],"text":null,"otherText":null},
          {"kind":"textRemoved","page":3,"otherPage":4,"areas":[],"otherAreas":[],"text":"gone","otherText":null}]}
        """.utf8))
    }

    func testTheFilterOffersOnlyTheKindsOfDifferenceThereAre() throws {
        let comparison = try comparison()
        XCTAssertEqual(comparison.categories, [.text, .pages])
        XCTAssertEqual(comparison.indices(in: .text), [0, 2])
        XCTAssertEqual(comparison.indices(in: nil), [0, 1, 2])
    }

    func testMovingStopsAtTheEndsAndSkipsWhatTheFilterHides() {
        var selection = DifferenceSelection(shown: [0, 2])
        XCTAssertFalse(selection.canGoBack)
        selection.move(by: 1)
        XCTAssertEqual(selection.current, 2)
        XCTAssertFalse(selection.canGoForward)
        selection.move(by: 1)
        XCTAssertEqual(selection.current, 2)
    }

    func testChangingTheFilterStaysAsCloseAsItCan() {
        var selection = DifferenceSelection(shown: [0, 1, 2], current: 1)
        selection.show([0, 2])
        XCTAssertEqual(selection.current, 2)
        selection.show([0, 1, 2])
        XCTAssertEqual(selection.current, 2)
        selection.show([0])
        XCTAssertEqual(selection.current, 0)
        selection.show([])
        XCTAssertNil(selection.current)
        selection.show([1])
        XCTAssertEqual(selection.current, 1)
    }
}
