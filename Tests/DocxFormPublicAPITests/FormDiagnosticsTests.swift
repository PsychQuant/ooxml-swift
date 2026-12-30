// Public surface used by macdoc word form (macdoc#373, #374, #375).
import XCTest
import DocxForm

final class FormDiagnosticsTests: XCTestCase {
    private func document(_ body: String) -> [UInt8] {
        let namespaces = #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
        return Array("<w:document \(namespaces)><w:body>\(body)</w:body></w:document>".utf8)
    }

    func testClassificationSeparatesMissingFromPresentButInvalidIds() throws {
        let xml = document("""
            <w:p/><w:p w14:paraId=""/><w:p w14:paraId="bad"/>
            <w:tbl><w:tr w14:paraId="0000FFFF"><w:tc>
            <w:p/><w:p w14:paraId="0000A001"/>
            </w:tc></w:tr></w:tbl>
            """)
        for grid in [false, true] {
            let report = try FormClassifier.classificationReport(documentXML: xml, numberingXML: nil, withCells: grid)
            XCTAssertEqual(report.missingParaIdCount, 2)
            XCTAssertEqual(report.paragraphs.map(\.paraId), ["", "bad", "0000A001"])
            XCTAssertEqual(report.paragraphs.last?.cell?.description, grid ? "t1:r1c1" : nil)
            XCTAssertEqual(report.paragraphs,
                           try FormClassifier.classify(documentXML: xml, numberingXML: nil, withCells: grid))
        }
    }

    func testUnaddressedDocumentIsDifferentFromAnEmptyDocument() throws {
        for grid in [false, true] {
            let report = try FormClassifier.classificationReport(
                documentXML: document("<w:p/><w:p><w:r><w:t>Label</w:t></w:r></w:p>"),
                numberingXML: nil, withCells: grid)
            XCTAssertTrue(report.paragraphs.isEmpty)
            XCTAssertEqual(report.missingParaIdCount, 2)
        }
        XCTAssertEqual(try FormClassifier.classificationReport(documentXML: document(""), numberingXML: nil)
            .missingParaIdCount, 0)
    }

    func testSparseEvidenceCountsDistinctParagraphsAndIndividualVotes() throws {
        let run = #"<w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t>One</w:t></w:r>"#
        let cells = (0..<10).map { i -> String in
            let runs = i == 0 ? run + run : "<w:r><w:t>Other</w:t></w:r>"
            return "<w:tc><w:p w14:paraId=\"0000A00\(i)\">\(runs)</w:p></w:tc>"
        }
        let xml = document("<w:tbl><w:tr>" + cells.joined() + "</w:tr></w:tbl>")
        let all = try TableDefaults.parse("0000A000=row:1")
        let plan = FormPlan(fields: ["0000A000", "0000A000"], tableDefaults: [all, all])
        let result = try plan.apply(toDocumentXML: xml)
        XCTAssertEqual(result.fieldSize, FieldSize(halfPoints: 28))
        XCTAssertTrue(result.fieldSizeWasDerived)
        let evidence = try XCTUnwrap(result.fieldSizeEvidence)
        XCTAssertEqual(evidence.totalFields, 10)
        XCTAssertEqual(evidence.fieldsWithExplicitSize, 1)
        XCTAssertEqual(evidence.sampleCount, 2)
    }

    func testOnlyTextlessFieldsUseTheMarkAndOverridesSkipInference() throws {
        let mark = #"<w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:pPr>"#
        let xml = document("""
            <w:tbl><w:tr><w:tc><w:p w14:paraId="0000A001">\(mark)</w:p></w:tc>
            <w:tc><w:p w14:paraId="0000A002">\(mark)<w:r><w:t>Text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            """)
        let plan = FormPlan(fields: ["0000A001", "0000A002"])
        let result = try plan.apply(toDocumentXML: xml)
        XCTAssertEqual(result.fieldSize?.halfPoints, 20)
        XCTAssertEqual(result.fieldSizeEvidence?.fieldsWithExplicitSize, 1)
        XCTAssertEqual(result.fieldSizeEvidence?.sampleCount, 1)
        var override = FormPlan(fields: ["0000A002"])
        XCTAssertThrowsError(try override.apply(toDocumentXML: xml)) {
            XCTAssertEqual($0 as? FormError, .noFieldSize)
        }
        override.fieldSize = FieldSize(halfPoints: 24)
        let manual = try override.apply(toDocumentXML: xml)
        XCTAssertFalse(manual.fieldSizeWasDerived)
        XCTAssertNil(manual.fieldSizeEvidence)
        XCTAssertNil(try FormPlan().apply(toDocumentXML: xml).fieldSizeEvidence)
    }

    func testPreviewAndApplyAgreeOnMergesSkipsAndOverlappingSelections() throws {
        let xml = document("""
            <w:tbl><w:tr>
            <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>
            <w:p w14:paraId="0000A001"><w:r><w:t>Label</w:t></w:r></w:p></w:tc>
            <w:tc><w:p w14:paraId="0000A002"><w:r><w:t>Answer</w:t></w:r></w:p>
            <w:p w14:paraId="0000A003"><w:r><w:t>continued</w:t></w:r></w:p></w:tc>
            <w:tc><w:p/></w:tc></w:tr></w:tbl>
            """)
        let narrow = try TableDefaults.parse("0000A001=col:2-4")
        let wide = try TableDefaults.parse("0000A001=col:1-3")
        var plan = FormPlan(fieldSize: FieldSize(halfPoints: 24), tableDefaults: [narrow])
        let preview = try plan.previewTableDefaults(in: xml)
        XCTAssertEqual(preview.map { $0.position.description }, ["t1:r1c1-2", "t1:r1c3", "t1:r1c4"])
        XCTAssertEqual(preview.map(\.status), [.partial, .selected, .unaddressable])
        XCTAssertEqual(preview.map(\.paragraphIds), [[], ["0000A002", "0000A003"], []])
        XCTAssertEqual(preview.map(\.text), ["Label", "Answer continued", ""])
        let result = try plan.apply(toDocumentXML: xml)
        let report = try XCTUnwrap(result.tableDefaultsReports.first)
        XCTAssertEqual(report.partialCells, ["r1c1-2"])
        XCTAssertEqual(report.fillCells, 1)
        XCTAssertEqual(report.skippedCells, ["r1c4"])
        let index = try XMLTagIndex(result.documentXML)
        let changedIds = index.elements(named: "w:p").compactMap { p -> String? in
            guard index.elementString(p).contains(#"<w:sz w:val="24"/>"#) else { return nil }
            return index.attribute("w14:paraId", of: p)
        }
        XCTAssertEqual(changedIds, preview.flatMap(\.paragraphIds))

        plan.tableDefaults = [narrow, wide, narrow]
        let union = try plan.previewTableDefaults(in: xml)
        XCTAssertEqual(union.map(\.status), [.selected, .selected, .unaddressable])
        XCTAssertEqual(union.flatMap(\.paragraphIds), ["0000A001", "0000A002", "0000A003"])
        let reports = try plan.apply(toDocumentXML: xml).tableDefaultsReports
        XCTAssertEqual(reports.flatMap(\.partialCells), [])
        XCTAssertEqual(reports.flatMap(\.skippedCells), ["r1c4"])
    }

    func testPreviewUsesCellTextAndTableNumbersInDocumentOrder() throws {
        let longText = String(repeating: "字", count: 40)
        let xml = document("""
            <w:tbl><w:tr><w:tc>
            <w:tbl><w:tr><w:tc><w:p w14:paraId="0000A001"><w:r><w:t>Inner</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            <w:p w14:paraId="0000A002"><w:r><w:t>\(longText)</w:t></w:r></w:p>
            </w:tc></w:tr></w:tbl>
            """)
        let plan = try FormPlan(tableDefaults: [TableDefaults.parse("0000A001=row:1"),
                                                 TableDefaults.parse("0000A002=row:1")])
        let preview = try plan.previewTableDefaults(in: xml)
        XCTAssertEqual(preview.map { $0.position.description }, ["t1:r1c1", "t2:r1c1"])
        XCTAssertEqual(preview.map(\.text), [String(longText.prefix(30)), "Inner"])
        XCTAssertEqual(preview.map(\.paragraphIds), [["0000A002"], ["0000A001"]])
    }

    func testPreviewAndApplyRefuseTheSameUnaddressedContent() throws {
        let xml = document("""
            <w:tbl><w:tr><w:tc><w:p w14:paraId="0000A001"/></w:tc>
            <w:tc><w:p><w:r><w:t>Answer</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            """)
        let plan = try FormPlan(tableDefaults: [TableDefaults.parse("0000A001=col:2")])
        let refusal = FormError.fillCellWithoutParaId("0000A001", cell: "r1c2")
        XCTAssertThrowsError(try plan.previewTableDefaults(in: xml)) { XCTAssertEqual($0 as? FormError, refusal) }
        XCTAssertThrowsError(try plan.apply(toDocumentXML: xml)) { XCTAssertEqual($0 as? FormError, refusal) }
    }
}
