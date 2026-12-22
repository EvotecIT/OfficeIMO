import Foundation
import XCTest
@testable import OfficeIMOStudioState

final class ConversionFormatsTests: XCTestCase {
    private func formats() throws -> ConversionSourceList {
        try JSONDecoder().decode(ConversionSourceList.self, from: Data("""
        {"abiVersion":4,"sources":[
          {"extension":".docx","name":"DOCX","targets":[{"route":"docx-pdf","name":"PDF","extension":".pdf"},{"route":"docx-epub","name":"EPUB","extension":".epub"}]},
          {"extension":".fb2.zip","name":"FictionBook","targets":[{"route":"fb2-epub","name":"EPUB","extension":".epub"}]},
          {"extension":".zip","name":"ZIP","targets":[{"route":"zip-pdf","name":"PDF","extension":".pdf"}]}]}
        """.utf8))
    }

    func testTheLongestExtensionNamesTheFormat() throws {
        let formats = try formats()
        XCTAssertEqual(formats.source(forFileNamed: "Novel.FB2.zip")?.name, "FictionBook")
        XCTAssertEqual(formats.source(forFileNamed: "Files.zip")?.name, "ZIP")
        XCTAssertNil(formats.source(forFileNamed: "Photo.raw"))
    }

    func testTheResultIsNamedAfterTheOriginalWithoutItsWholeExtension() throws {
        let formats = try formats()
        XCTAssertEqual(formats.baseName(ofFileNamed: "Novel.fb2.zip"), "Novel")
        XCTAssertEqual(formats.baseName(ofFileNamed: "Report v1.2.docx"), "Report v1.2")
        XCTAssertEqual(formats.baseName(ofFileNamed: ".docx"), ".docx")
    }

    func testEveryStageTheEngineReportsBeforeItFinishesIsShown() {
        XCTAssertEqual(["validate", "execute", "validate-output", "publish"].compactMap(ConversionStage.init(rawValue:)).count, 4)
    }
}
