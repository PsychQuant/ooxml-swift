import XCTest
@testable import DocxForm

/// An attribute without a quoted value (#253).
final class Issue253UnquotedAttributeTests: XCTestCase {

    /// The attributes after such a one could not be read, so a paragraph lost
    /// its `w14:paraId` and was left out without a word.
    func testAnAttributeWithoutAQuotedValueIsRefused() throws {
        for tag in ["<w:p w:rsidR=00AB12CD w14:paraId=\"0000F003\"/>", "<w:p w14:paraId=0000F004/>",
                    "<w:p w14:paraId=0000F004></w:p>", "<w:p hidden w14:paraId=\"0000F003\"/>",
                    "<w:p w:rsidR= w14:paraId=\"0000F003\"/>", "<w:p \"0000F003\"/>"] {
            let document = TestXML.document(tag + TestXML.bodySection)
            XCTAssertThrowsError(try FormClassifier.classify(documentXML: document, numberingXML: nil), tag) {
                guard case XMLScanError.malformedAttribute = $0 else { return XCTFail("\(tag): \($0)") }
            }
        }
        let start = "<w:p".utf8.count + 1
        XCTAssertThrowsError(try XMLTagIndex("<w:p a=1/>")) {
            XCTAssertEqual($0 as? XMLScanError, .malformedAttribute(at: start))
        }
    }

    func testQuotedValuesAreReadHoweverTheyAreSpaced() throws {
        for tag in ["<w:p x = '>' w14:paraId\r\n=\t\"0000F003\" />", "<w:p x=\"a='b'\"w14:paraId='0000F003'/>",
                    "<w:p x=\"\" w14:paraId=\"0000F003\"></w:p >"] {
            let index = try XMLTagIndex(tag)
            XCTAssertEqual(index.attribute("w14:paraId", of: 0), "0000F003", tag)
        }
    }
}
