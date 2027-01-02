import Foundation

// MARK: - Table of Contents (TOC)

/// 目錄欄位
public struct TableOfContents {
    public var title: String?                  // 目錄標題
    public var headingLevels: ClosedRange<Int> // 包含的標題層級 (1-9)
    public var includePageNumbers: Bool        // 是否包含頁碼
    public var rightAlignPageNumbers: Bool     // 頁碼是否右對齊
    public var useHyperlinks: Bool             // 是否使用超連結
    public var tabLeader: TabLeader            // 定位線類型

    public init(
        title: String? = nil,
        headingLevels: ClosedRange<Int> = 1...3,
        includePageNumbers: Bool = true,
        rightAlignPageNumbers: Bool = true,
        useHyperlinks: Bool = true,
        tabLeader: TabLeader = .dot
    ) {
        self.title = title
        self.headingLevels = headingLevels
        self.includePageNumbers = includePageNumbers
        self.rightAlignPageNumbers = rightAlignPageNumbers
        self.useHyperlinks = useHyperlinks
        self.tabLeader = tabLeader
    }
}

/// 定位線類型
public enum TabLeader: String, Codable {
    case none = "none"
    case dot = "dot"
    case hyphen = "hyphen"
    case underscore = "underscore"
}

// MARK: - TOC XML Generation

extension TableOfContents {
    /// 產生目錄欄位的 XML
    func toXML() -> String {
        var xml = ""

        // 目錄標題（如果有）
        if let title = title {
            xml += """
            <w:p>
                <w:pPr>
                    <w:pStyle w:val="TOCHeading"/>
                </w:pPr>
                <w:r>
                    <w:t>\(escapeXML(title))</w:t>
                </w:r>
            </w:p>
            """
        }

        // 目錄開始 - 使用 SDT (Structured Document Tag)
        xml += """
        <w:sdt>
            <w:sdtPr>
                <w:docPartObj>
                    <w:docPartGallery w:val="Table of Contents"/>
                    <w:docPartUnique/>
                </w:docPartObj>
            </w:sdtPr>
            <w:sdtContent>
        """

        // 目錄欄位開始
        xml += """
            <w:p>
                <w:r>
                    <w:fldChar w:fldCharType="begin"/>
                </w:r>
                <w:r>
                    <w:instrText xml:space="preserve"> TOC \\o "\(headingLevels.lowerBound)-\(headingLevels.upperBound)"</w:instrText>
                </w:r>
        """

        // 欄位選項
        if useHyperlinks {
            xml += """
                <w:r>
                    <w:instrText xml:space="preserve"> \\h</w:instrText>
                </w:r>
            """
        }

        if !includePageNumbers {
            xml += """
                <w:r>
                    <w:instrText xml:space="preserve"> \\n</w:instrText>
                </w:r>
            """
        }

        // 欄位分隔和結束
        xml += """
                <w:r>
                    <w:fldChar w:fldCharType="separate"/>
                </w:r>
                <w:r>
                    <w:t>Update this field to generate table of contents.</w:t>
                </w:r>
                <w:r>
                    <w:fldChar w:fldCharType="end"/>
                </w:r>
            </w:p>
        """

        // SDT 結束
        xml += """
            </w:sdtContent>
        </w:sdt>
        """

        return xml
    }

    private func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

// MARK: - Form Controls

/// 表單文字欄位
public struct FormTextField {
    public var name: String                // 欄位名稱
    public var defaultValue: String?       // 預設值
    public var maxLength: Int?             // 最大長度
    public var helpText: String?           // 說明文字

    public init(name: String, defaultValue: String? = nil, maxLength: Int? = nil, helpText: String? = nil) {
        self.name = name
        self.defaultValue = defaultValue
        self.maxLength = maxLength
        self.helpText = helpText
    }
}

extension FormTextField {
    /// 產生表單文字欄位的 XML
    func toXML() -> String {
        var xml = "<w:sdt>"

        // SDT 屬性
        xml += "<w:sdtPr>"
        xml += "<w:alias w:val=\"\(escapeXML(name))\"/>"
        xml += "<w:tag w:val=\"\(escapeXML(name))\"/>"
        xml += "<w:text/>"
        xml += "</w:sdtPr>"

        // SDT 內容
        xml += "<w:sdtContent>"
        xml += "<w:r>"
        if let value = defaultValue {
            xml += "<w:t>\(escapeXML(value))</w:t>"
        } else {
            xml += "<w:t>          </w:t>"  // 空白佔位
        }
        xml += "</w:r>"
        xml += "</w:sdtContent>"

        xml += "</w:sdt>"
        return xml
    }

    private func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

/// 核取方塊
public struct FormCheckbox {
    public var name: String            // 欄位名稱
    public var isChecked: Bool         // 是否勾選
    public var checkedSymbol: String   // 勾選時的符號
    public var uncheckedSymbol: String // 未勾選時的符號

    public init(name: String, isChecked: Bool = false, checkedSymbol: String = "☒", uncheckedSymbol: String = "☐") {
        self.name = name
        self.isChecked = isChecked
        self.checkedSymbol = checkedSymbol
        self.uncheckedSymbol = uncheckedSymbol
    }
}

extension FormCheckbox {
    /// 產生核取方塊的 XML
    func toXML() -> String {
        var xml = "<w:sdt>"

        // SDT 屬性
        xml += "<w:sdtPr>"
        xml += "<w:alias w:val=\"\(escapeXML(name))\"/>"
        xml += "<w:tag w:val=\"\(escapeXML(name))\"/>"
        xml += "<w14:checkbox xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\">"
        xml += "<w14:checked w14:val=\"\(isChecked ? "1" : "0")\"/>"
        xml += "<w14:checkedState w14:val=\"2612\" w14:font=\"MS Gothic\"/>"
        xml += "<w14:uncheckedState w14:val=\"2610\" w14:font=\"MS Gothic\"/>"
        xml += "</w14:checkbox>"
        xml += "</w:sdtPr>"

        // SDT 內容
        xml += "<w:sdtContent>"
        xml += "<w:r>"
        xml += "<w:rPr><w:rFonts w:ascii=\"MS Gothic\" w:hAnsi=\"MS Gothic\" w:hint=\"eastAsia\"/></w:rPr>"
        xml += "<w:t>\(isChecked ? "☒" : "☐")</w:t>"
        xml += "</w:r>"
        xml += "</w:sdtContent>"

        xml += "</w:sdt>"
        return xml
    }

    private func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

/// 下拉選單
public struct FormDropdown {
    public var name: String            // 欄位名稱
    public var options: [String]       // 選項列表
    public var selectedIndex: Int      // 選中的索引

    public init(name: String, options: [String], selectedIndex: Int = 0) {
        self.name = name
        self.options = options
        self.selectedIndex = min(selectedIndex, options.count - 1)
    }
}

extension FormDropdown {
    /// 產生下拉選單的 XML
    func toXML() -> String {
        var xml = "<w:sdt>"

        // SDT 屬性
        xml += "<w:sdtPr>"
        xml += "<w:alias w:val=\"\(escapeXML(name))\"/>"
        xml += "<w:tag w:val=\"\(escapeXML(name))\"/>"
        xml += "<w:dropDownList>"
        for (index, option) in options.enumerated() {
            xml += "<w:listItem w:displayText=\"\(escapeXML(option))\" w:value=\"\(index)\"/>"
        }
        xml += "</w:dropDownList>"
        xml += "</w:sdtPr>"

        // SDT 內容
        xml += "<w:sdtContent>"
        xml += "<w:r>"
        let selectedValue = options.indices.contains(selectedIndex) ? options[selectedIndex] : ""
        xml += "<w:t>\(escapeXML(selectedValue))</w:t>"
        xml += "</w:r>"
        xml += "</w:sdtContent>"

        xml += "</w:sdt>"
        return xml
    }

    private func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

// MARK: - Mathematical Equations (OMML)

/// Office 數學公式
///
/// - Warning: This flat `latex` + `processLatex` approach produces a single
///   `<m:r><m:t>processed_string</m:t></m:r>` (plain math run) instead of
///   structured OMML. Word renders it as text, not as a live equation.
///   Use the `MathComponent` AST (`MathRun`, `MathFraction`, `MathRadical`,
///   `MathSubSuperScript`, `MathNary`, etc.) for structurally correct
///   equations. See `MathComponent.swift`.
@available(*, deprecated, message: "Use MathComponent AST (MathRun, MathFraction, etc.) for structurally correct OMML; MathEquation produces flat string output and will be removed in ooxml-swift 1.0.")
public struct MathEquation {
    public var latex: String           // LaTeX 格式的公式
    public var displayMode: Bool       // 是否為獨立區塊（true）或行內（false）

    public init(latex: String, displayMode: Bool = false) {
        self.latex = latex
        self.displayMode = displayMode
    }
}

extension MathEquation {
    /// 產生 OMML 格式的數學公式 XML
    /// 注意：這是簡化版本，僅支援基本公式
    func toXML() -> String {
        // OMML (Office Math Markup Language) 基本結構
        var xml = ""

        if displayMode {
            // 獨立區塊公式
            xml += "<w:p>"
            xml += "<w:pPr><w:jc w:val=\"center\"/></w:pPr>"
        }

        xml += "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">"

        // 簡單轉換 LaTeX 到 OMML
        // 這是一個基礎實作，僅支援簡單文字
        let processedText = processLatex(latex)
        xml += "<m:r><m:t>\(escapeXML(processedText))</m:t></m:r>"

        xml += "</m:oMath>"

        if displayMode {
            xml += "</w:p>"
        }

        return xml
    }

    /// 基礎 LaTeX 處理（簡化版）
    private func processLatex(_ latex: String) -> String {
        var result = latex
        // 移除一些 LaTeX 指令，保留內容
        result = result.replacingOccurrences(of: "\\frac{", with: "(")
        result = result.replacingOccurrences(of: "}{", with: ")/(")
        result = result.replacingOccurrences(of: "\\sqrt{", with: "√(")
        result = result.replacingOccurrences(of: "\\sum", with: "∑")
        result = result.replacingOccurrences(of: "\\int", with: "∫")
        result = result.replacingOccurrences(of: "\\alpha", with: "α")
        result = result.replacingOccurrences(of: "\\beta", with: "β")
        result = result.replacingOccurrences(of: "\\gamma", with: "γ")
        result = result.replacingOccurrences(of: "\\pi", with: "π")
        result = result.replacingOccurrences(of: "\\infty", with: "∞")
        result = result.replacingOccurrences(of: "^{", with: "^")
        result = result.replacingOccurrences(of: "_{", with: "_")
        result = result.replacingOccurrences(of: "}", with: "")
        result = result.replacingOccurrences(of: "{", with: "")
        result = result.replacingOccurrences(of: "\\", with: "")
        return result
    }

    private func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

// MARK: - Advanced Text Formatting

/// 段落邊框
public struct ParagraphBorder: Equatable {
    public var top: ParagraphBorderStyle?
    public var bottom: ParagraphBorderStyle?
    public var left: ParagraphBorderStyle?
    public var right: ParagraphBorderStyle?
    public var between: ParagraphBorderStyle?  // 段落之間的邊框
    /// PsychQuant/ooxml-swift#179: `CT_PBdr` 的第六邊——多欄排版時欄與欄之間
    /// 的邊框（ECMA-376 §17.3.1.4）。
    public var bar: ParagraphBorderStyle?

    public init(
        top: ParagraphBorderStyle? = nil,
        bottom: ParagraphBorderStyle? = nil,
        left: ParagraphBorderStyle? = nil,
        right: ParagraphBorderStyle? = nil,
        between: ParagraphBorderStyle? = nil,
        bar: ParagraphBorderStyle? = nil
    ) {
        self.top = top
        self.bottom = bottom
        self.left = left
        self.right = right
        self.between = between
        self.bar = bar
    }

    /// 便利方法：建立四邊相同的邊框
    public static func all(_ style: ParagraphBorderStyle) -> ParagraphBorder {
        ParagraphBorder(top: style, bottom: style, left: style, right: style)
    }
}

/// 邊框樣式
public struct ParagraphBorderStyle: Equatable {
    public var type: ParagraphBorderType
    public var color: String       // 十六進位顏色碼
    public var size: Int           // 邊框寬度 (1/8 點)
    public var space: Int          // 與文字間距 (點)

    /// PsychQuant/ooxml-swift#179: `CT_Border` 的 theme 色與旗標屬性。
    /// `themeColor` 指到主題色盤（`ST_ThemeColor`），`themeTint`／
    /// `themeShade` 是套在該主題色上的加亮／加深係數（16 進位字串）；
    /// `color` 仍是解析後的固定 RGB 備援值，Word 兩者都寫。`shadow`／`frame`
    /// 是 `ST_OnOff`。
    public var themeColor: String?
    public var themeTint: String?
    public var themeShade: String?
    public var shadow: Bool?
    public var frame: Bool?

    public init(type: ParagraphBorderType = .single, color: String = "000000", size: Int = 4, space: Int = 1,
                themeColor: String? = nil, themeTint: String? = nil, themeShade: String? = nil,
                shadow: Bool? = nil, frame: Bool? = nil) {
        self.type = type
        self.color = color
        self.size = size
        self.space = space
        self.themeColor = themeColor
        self.themeTint = themeTint
        self.themeShade = themeShade
        self.shadow = shadow
        self.frame = frame
    }
}

/// 邊框類型（段落專用）
public enum ParagraphBorderType: String, Codable {
    case none = "none"
    case single = "single"
    case thick = "thick"
    case double = "double"
    case dotted = "dotted"
    case dashed = "dashed"
    case dashDotStroked = "dashDotStroked"
    case threeDEmboss = "threeDEmboss"
    case threeDEngrave = "threeDEngrave"
    case wave = "wave"
}

extension ParagraphBorder {
    /// 一邊的完整屬性字串（PsychQuant/ooxml-swift#179 起含 theme*／shadow／frame）。
    private func sideXML(_ name: String, _ style: ParagraphBorderStyle) -> String {
        var attrs = "w:val=\"\(style.type.rawValue)\" w:sz=\"\(style.size)\" w:space=\"\(style.space)\" w:color=\"\(escapeXMLAttribute(style.color))\""
        if let themeColor = style.themeColor { attrs += " w:themeColor=\"\(escapeXMLAttribute(themeColor))\"" }
        if let themeTint = style.themeTint { attrs += " w:themeTint=\"\(escapeXMLAttribute(themeTint))\"" }
        if let themeShade = style.themeShade { attrs += " w:themeShade=\"\(escapeXMLAttribute(themeShade))\"" }
        if let shadow = style.shadow { attrs += " w:shadow=\"\(shadow ? "1" : "0")\"" }
        if let frame = style.frame { attrs += " w:frame=\"\(frame ? "1" : "0")\"" }
        return "<w:\(name) \(attrs)/>"
    }

    /// 產生段落邊框的 XML
    func toXML() -> String {
        var xml = "<w:pBdr>"

        // v0.19.5+ (#56 R5 P0 #3): caller-controlled border colors routed
        // through escapeXMLAttribute (MCP `set_paragraph_border`).
        // v3.13.0+ (#175): ECMA-376 `CT_PBdr` 順序是 top, left, bottom, right,
        // between, bar（修正前 bottom 排在 left 之前）。
        if let top = top { xml += sideXML("top", top) }
        if let left = left { xml += sideXML("left", left) }
        if let bottom = bottom { xml += sideXML("bottom", bottom) }
        if let right = right { xml += sideXML("right", right) }
        if let between = between { xml += sideXML("between", between) }
        // PsychQuant/ooxml-swift#179: bar — CT_PBdr's sixth (last) child.
        if let bar = bar { xml += sideXML("bar", bar) }

        xml += "</w:pBdr>"
        return xml
    }
}

/// 段落底色（使用 Table.swift 中的 CellShading 結構）
public typealias ParagraphShading = CellShading

/// 字元間距設定
public struct CharacterSpacing: Equatable {
    public var spacing: Int?       // 字元間距 (1/20 點，正值增加，負值減少)
    public var position: Int?      // 位置調整（上升/下降）
    public var kern: Int?          // 字距調整起始點數

    public init(spacing: Int? = nil, position: Int? = nil, kern: Int? = nil) {
        self.spacing = spacing
        self.position = position
        self.kern = kern
    }
}

extension CharacterSpacing {
    /// 產生字元間距的 XML（在 rPr 內使用）
    func toXML() -> String {
        var xml = ""

        if let spacing = spacing {
            xml += "<w:spacing w:val=\"\(spacing)\"/>"
        }
        if let position = position {
            xml += "<w:position w:val=\"\(position)\"/>"
        }
        if let kern = kern {
            xml += "<w:kern w:val=\"\(kern)\"/>"
        }

        return xml
    }
}

/// 文字效果
public enum TextEffect: String, Codable {
    case blinkBackground = "blinkBackground"
    case lights = "lights"
    case antsBlack = "antsBlack"
    case antsRed = "antsRed"
    case shimmer = "shimmer"
    case sparkle = "sparkle"
    case none = "none"
}

extension TextEffect {
    /// 產生文字效果的 XML（在 rPr 內使用）
    func toXML() -> String {
        if self == .none {
            return ""
        }
        return "<w:effect w:val=\"\(rawValue)\"/>"
    }
}

// MARK: - Field Code Base

/// 通用欄位代碼基礎
public protocol FieldCode {
    var fieldInstruction: String { get }
    var cachedResult: String? { get }
}

extension FieldCode {
    /// 產生欄位 XML（5-run `<w:fldChar>` begin/separate/end structure）
    ///
    /// `fieldInstruction` and `cachedResult` are plain text and are escaped here.
    public func toFieldXML() -> String {
        var xml = ""
        xml += "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
        xml += "<w:r><w:instrText xml:space=\"preserve\"> \(fieldInstruction.xmlEscaped(.text)) </w:instrText></w:r>"
        xml += "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
        xml += "<w:r><w:t>\(escapeXMLForField(cachedResult ?? ""))</w:t></w:r>"
        xml += "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"
        return xml
    }

    private func escapeXMLForField(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

// MARK: - IF Field (條件判斷欄位)

/// IF 條件判斷欄位
/// 語法: IF expression operator expression "trueText" "falseText"
public struct IFField: FieldCode {
    public var leftOperand: String         // 左運算元（可以是欄位參照或值）
    public var comparisonOperator: ComparisonOperator
    public var rightOperand: String        // 右運算元
    public var trueText: String            // 條件為真時顯示
    public var falseText: String           // 條件為假時顯示
    public var cachedResult: String?

    /// 比較運算子
    public enum ComparisonOperator: String {
        case equal = "="
        case notEqual = "<>"
        case lessThan = "<"
        case greaterThan = ">"
        case lessThanOrEqual = "<="
        case greaterThanOrEqual = ">="
    }

    public init(
        leftOperand: String,
        comparisonOperator: ComparisonOperator,
        rightOperand: String,
        trueText: String,
        falseText: String,
        cachedResult: String? = nil
    ) {
        self.leftOperand = leftOperand
        self.comparisonOperator = comparisonOperator
        self.rightOperand = rightOperand
        self.trueText = trueText
        self.falseText = falseText
        self.cachedResult = cachedResult
    }

    public var fieldInstruction: String {
        // IF "leftOperand" operator "rightOperand" "trueText" "falseText"
        return "IF \"\(leftOperand)\" \(comparisonOperator.rawValue) \"\(rightOperand)\" \"\(trueText)\" \"\(falseText)\""
    }

    /// 便利建構：檢查欄位是否為空
    public static func ifEmpty(fieldName: String, trueText: String, falseText: String) -> IFField {
        return IFField(
            leftOperand: "{ MERGEFIELD \(fieldName) }",
            comparisonOperator: .equal,
            rightOperand: "",
            trueText: trueText,
            falseText: falseText
        )
    }

    /// 便利建構：檢查欄位是否等於某值
    public static func ifEquals(fieldName: String, value: String, trueText: String, falseText: String) -> IFField {
        return IFField(
            leftOperand: "{ MERGEFIELD \(fieldName) }",
            comparisonOperator: .equal,
            rightOperand: value,
            trueText: trueText,
            falseText: falseText
        )
    }
}

// MARK: - Calculation Field (計算欄位)

/// 計算欄位
/// 語法: = expression [bookmark] [\# "numeric-picture"]
public struct CalculationField: FieldCode {
    public var expression: String          // 數學表達式
    public var bookmark: String?           // 可選書籤名稱（用於儲存結果）
    public var numberFormat: String?       // 數字格式（如 "#,##0.00"）
    public var cachedResult: String?

    public init(expression: String, bookmark: String? = nil, numberFormat: String? = nil, cachedResult: String? = nil) {
        self.expression = expression
        self.bookmark = bookmark
        self.numberFormat = numberFormat
        self.cachedResult = cachedResult
    }

    public var fieldInstruction: String {
        var instruction = "= \(expression)"
        if let bookmark = bookmark {
            instruction += " \(bookmark)"
        }
        if let format = numberFormat {
            instruction += " \\# \"\(format)\""
        }
        return instruction
    }

    /// 基本運算子
    public enum Operator: String {
        case add = "+"
        case subtract = "-"
        case multiply = "*"
        case divide = "/"
        case percent = "%"
        case power = "^"
    }

    /// 便利建構：加總表格儲存格
    public static func sum(above: Bool = true, bookmark: String? = nil, format: String? = "#,##0") -> CalculationField {
        return CalculationField(
            expression: above ? "SUM(ABOVE)" : "SUM(LEFT)",
            bookmark: bookmark,
            numberFormat: format
        )
    }

    /// 便利建構：平均值
    public static func average(above: Bool = true, bookmark: String? = nil, format: String? = "#,##0.00") -> CalculationField {
        return CalculationField(
            expression: above ? "AVERAGE(ABOVE)" : "AVERAGE(LEFT)",
            bookmark: bookmark,
            numberFormat: format
        )
    }

    /// 便利建構：計數
    public static func count(above: Bool = true, bookmark: String? = nil) -> CalculationField {
        return CalculationField(
            expression: above ? "COUNT(ABOVE)" : "COUNT(LEFT)",
            bookmark: bookmark,
            numberFormat: "#,##0"
        )
    }

    /// 便利建構：最大值
    public static func max(above: Bool = true, bookmark: String? = nil, format: String? = "#,##0") -> CalculationField {
        return CalculationField(
            expression: above ? "MAX(ABOVE)" : "MAX(LEFT)",
            bookmark: bookmark,
            numberFormat: format
        )
    }

    /// 便利建構：最小值
    public static func min(above: Bool = true, bookmark: String? = nil, format: String? = "#,##0") -> CalculationField {
        return CalculationField(
            expression: above ? "MIN(ABOVE)" : "MIN(LEFT)",
            bookmark: bookmark,
            numberFormat: format
        )
    }

    /// 便利建構：書籤相乘
    public static func multiply(bookmark1: String, bookmark2: String, format: String? = "#,##0") -> CalculationField {
        return CalculationField(
            expression: "\(bookmark1)*\(bookmark2)",
            numberFormat: format
        )
    }
}

// MARK: - Date/Time Fields (日期時間欄位)

/// 日期時間欄位類型
public enum DateTimeFieldType: String {
    case date = "DATE"              // 目前日期
    case time = "TIME"              // 目前時間
    case createDate = "CREATEDATE"  // 文件建立日期
    case saveDate = "SAVEDATE"      // 最後儲存日期
    case printDate = "PRINTDATE"    // 最後列印日期
    case editTime = "EDITTIME"      // 總編輯時間（分鐘）
}

/// 日期時間欄位
public struct DateTimeField: FieldCode {
    public var type: DateTimeFieldType
    public var dateFormat: String?         // 日期格式（如 "yyyy/MM/dd"）
    public var useLastUsedFormat: Bool     // 使用上次使用的格式
    public var cachedResult: String?

    /// 常用日期格式
    public enum DateFormat: String {
        case shortDate = "yyyy/M/d"
        case longDate = "yyyy年M月d日"
        case shortDateTime = "yyyy/M/d H:mm"
        case longDateTime = "yyyy年M月d日 H:mm:ss"
        case timeOnly = "H:mm:ss"
        case monthYear = "yyyy年M月"
        case dayMonthYear = "d/M/yyyy"
        case iso8601 = "yyyy-MM-dd"
        case custom = ""
    }

    public init(
        type: DateTimeFieldType = .date,
        dateFormat: String? = nil,
        useLastUsedFormat: Bool = false,
        cachedResult: String? = nil
    ) {
        self.type = type
        self.dateFormat = dateFormat
        self.useLastUsedFormat = useLastUsedFormat
        self.cachedResult = cachedResult
    }

    public var fieldInstruction: String {
        var instruction = type.rawValue
        if useLastUsedFormat {
            instruction += " \\l"
        } else if let format = dateFormat {
            instruction += " \\@ \"\(format)\""
        }
        return instruction
    }

    /// 便利建構：今天日期
    public static func today(format: DateFormat = .shortDate) -> DateTimeField {
        return DateTimeField(type: .date, dateFormat: format.rawValue)
    }

    /// 便利建構：目前時間
    public static func now(includeDate: Bool = false) -> DateTimeField {
        if includeDate {
            return DateTimeField(type: .date, dateFormat: DateFormat.shortDateTime.rawValue)
        } else {
            return DateTimeField(type: .time, dateFormat: DateFormat.timeOnly.rawValue)
        }
    }

    /// 便利建構：文件建立日期
    public static func created(format: DateFormat = .longDate) -> DateTimeField {
        return DateTimeField(type: .createDate, dateFormat: format.rawValue)
    }

    /// 便利建構：最後修改日期
    public static func lastSaved(format: DateFormat = .longDateTime) -> DateTimeField {
        return DateTimeField(type: .saveDate, dateFormat: format.rawValue)
    }
}

// MARK: - Document Information Fields (文件資訊欄位)

/// 文件資訊欄位類型
public enum DocumentInfoFieldType: String {
    // 頁面資訊
    case page = "PAGE"              // 目前頁碼
    case numPages = "NUMPAGES"      // 總頁數
    case sectionPages = "SECTIONPAGES"  // 本節頁數

    // 文件屬性
    case fileName = "FILENAME"       // 檔案名稱
    case fileSize = "FILESIZE"       // 檔案大小
    case author = "AUTHOR"           // 作者
    case title = "TITLE"             // 標題
    case subject = "SUBJECT"         // 主旨
    case keywords = "KEYWORDS"       // 關鍵字
    case comments = "COMMENTS"       // 註解
    case lastSavedBy = "LASTSAVEDBY" // 最後儲存者
    case revNum = "REVNUM"           // 修訂版本號

    // 統計資訊
    case numChars = "NUMCHARS"       // 字元數
    case numWords = "NUMWORDS"       // 字數
}

/// 文件資訊欄位
public struct DocumentInfoField: FieldCode {
    public var type: DocumentInfoFieldType
    public var includePath: Bool           // 是否包含路徑（用於 FILENAME）
    public var format: String?             // 格式（用於數字類型）
    public var cachedResult: String?

    public init(
        type: DocumentInfoFieldType,
        includePath: Bool = false,
        format: String? = nil,
        cachedResult: String? = nil
    ) {
        self.type = type
        self.includePath = includePath
        self.format = format
        self.cachedResult = cachedResult
    }

    public var fieldInstruction: String {
        var instruction = type.rawValue
        if type == .fileName && includePath {
            instruction += " \\p"
        }
        if let format = format {
            instruction += " \\# \"\(format)\""
        }
        return instruction
    }

    /// 便利建構：頁碼
    public static func pageNumber(format: String? = nil) -> DocumentInfoField {
        return DocumentInfoField(type: .page, format: format)
    }

    /// 便利建構：頁碼/總頁數 格式
    public static func pageOfTotal() -> String {
        let pageField = DocumentInfoField(type: .page)
        let totalField = DocumentInfoField(type: .numPages)
        return pageField.toFieldXML() + "<w:r><w:t>/</w:t></w:r>" + totalField.toFieldXML()
    }

    /// 便利建構：檔案名稱
    public static func fileName(withPath: Bool = false) -> DocumentInfoField {
        return DocumentInfoField(type: .fileName, includePath: withPath)
    }

    /// 便利建構：作者
    public static func author() -> DocumentInfoField {
        return DocumentInfoField(type: .author)
    }

    /// 便利建構：字數
    public static func wordCount(format: String? = "#,##0") -> DocumentInfoField {
        return DocumentInfoField(type: .numWords, format: format)
    }
}

// MARK: - Reference Fields (參照欄位)

/// 參照欄位類型
public enum ReferenceFieldType: String {
    case ref = "REF"                // 書籤參照
    case pageRef = "PAGEREF"        // 頁碼參照
    case noteRef = "NOTEREF"        // 註腳/尾註參照
}

/// 參照欄位
public struct ReferenceField: FieldCode {
    public var type: ReferenceFieldType
    public var bookmarkName: String        // 書籤名稱
    public var includeAboveBelow: Bool     // 是否包含「上方」/「下方」文字
    public var createHyperlink: Bool       // 是否建立超連結
    public var cachedResult: String?

    public init(
        type: ReferenceFieldType = .ref,
        bookmarkName: String,
        includeAboveBelow: Bool = false,
        createHyperlink: Bool = false,
        cachedResult: String? = nil
    ) {
        self.type = type
        self.bookmarkName = bookmarkName
        self.includeAboveBelow = includeAboveBelow
        self.createHyperlink = createHyperlink
        self.cachedResult = cachedResult
    }

    public var fieldInstruction: String {
        var instruction = "\(type.rawValue) \(bookmarkName)"
        if includeAboveBelow {
            instruction += " \\p"
        }
        if createHyperlink {
            instruction += " \\h"
        }
        return instruction
    }

    /// 便利建構：書籤參照
    public static func bookmark(_ name: String, hyperlink: Bool = true) -> ReferenceField {
        return ReferenceField(type: .ref, bookmarkName: name, createHyperlink: hyperlink)
    }

    /// 便利建構：頁碼參照
    public static func pageOf(_ bookmarkName: String, hyperlink: Bool = true) -> ReferenceField {
        return ReferenceField(type: .pageRef, bookmarkName: bookmarkName, createHyperlink: hyperlink)
    }
}

// MARK: - StyleRef Field (樣式參照欄位)

/// 樣式參照欄位：顯示目前游標位置所在的指定 heading 段落內容
/// 常用於 caption 的章節編號（例：`STYLEREF 1 \s` 取第 1 層章節的編號前綴）
public struct StyleRefField: FieldCode {
    public var headingLevel: Int              // 標題層級（1-9）
    public var suppressNonDelimiter: Bool     // \s — 只顯示分隔符之前的部分
    public var insertPositionBeforeRef: Bool  // \l — 搜尋方向改為向後
    public var cachedResult: String?

    public init(
        headingLevel: Int,
        suppressNonDelimiter: Bool = false,
        insertPositionBeforeRef: Bool = false,
        cachedResult: String? = nil
    ) {
        self.headingLevel = headingLevel
        self.suppressNonDelimiter = suppressNonDelimiter
        self.insertPositionBeforeRef = insertPositionBeforeRef
        self.cachedResult = cachedResult
    }

    public var fieldInstruction: String {
        var instruction = "STYLEREF \(headingLevel)"
        if suppressNonDelimiter {
            instruction += " \\s"
        }
        if insertPositionBeforeRef {
            instruction += " \\l"
        }
        return instruction
    }
}

// MARK: - Sequence Field (序列欄位)

/// 序列欄位（自動編號）
public struct SequenceField: FieldCode {
    public var identifier: String          // 序列識別符（如 "Figure", "Table"）
    public var format: SequenceFormat      // 編號格式
    public var resetLevel: Int?            // 重設層級（對應標題層級）
    public var hideResult: Bool            // 是否隱藏結果
    public var cachedResult: String?

    /// 序列編號格式
    public enum SequenceFormat: String {
        case arabic = ""            // 1, 2, 3
        case alphabetic = "\\* ALPHABETIC"  // A, B, C
        case lowerAlphabetic = "\\* alphabetic"  // a, b, c
        case roman = "\\* ROMAN"    // I, II, III
        case lowerRoman = "\\* roman"  // i, ii, iii
    }

    public init(
        identifier: String,
        format: SequenceFormat = .arabic,
        resetLevel: Int? = nil,
        hideResult: Bool = false,
        cachedResult: String? = nil
    ) {
        self.identifier = identifier
        self.format = format
        self.resetLevel = resetLevel
        self.hideResult = hideResult
        self.cachedResult = cachedResult
    }

    public var fieldInstruction: String {
        var instruction = "SEQ \(identifier)"
        if !format.rawValue.isEmpty {
            instruction += " \(format.rawValue)"
        }
        if let level = resetLevel {
            instruction += " \\s \(level)"
        }
        if hideResult {
            instruction += " \\h"
        }
        return instruction
    }

    /// 便利建構：圖片編號
    public static func figure(resetOnHeading: Int? = 1) -> SequenceField {
        return SequenceField(identifier: "Figure", resetLevel: resetOnHeading)
    }

    /// 便利建構：表格編號
    public static func table(resetOnHeading: Int? = 1) -> SequenceField {
        return SequenceField(identifier: "Table", resetLevel: resetOnHeading)
    }

    /// 便利建構：章節編號
    public static func chapter() -> SequenceField {
        return SequenceField(identifier: "Chapter")
    }
}

// MARK: - Mail Merge Fields (合併列印欄位)

/// 合併列印欄位
public struct MergeField: FieldCode {
    public var fieldName: String           // 欄位名稱
    public var textBefore: String?         // 前置文字（僅當欄位非空時顯示）
    public var textAfter: String?          // 後置文字（僅當欄位非空時顯示）
    public var isMapped: Bool              // 是否為對應欄位
    public var verticalFormatting: Bool    // 是否垂直格式化
    public var cachedResult: String?

    public init(
        fieldName: String,
        textBefore: String? = nil,
        textAfter: String? = nil,
        isMapped: Bool = false,
        verticalFormatting: Bool = false,
        cachedResult: String? = nil
    ) {
        self.fieldName = fieldName
        self.textBefore = textBefore
        self.textAfter = textAfter
        self.isMapped = isMapped
        self.verticalFormatting = verticalFormatting
        self.cachedResult = cachedResult
    }

    public var fieldInstruction: String {
        var instruction = "MERGEFIELD \(fieldName)"
        if let before = textBefore {
            instruction += " \\b \"\(before)\""
        }
        if let after = textAfter {
            instruction += " \\f \"\(after)\""
        }
        if isMapped {
            instruction += " \\m"
        }
        if verticalFormatting {
            instruction += " \\v"
        }
        return instruction
    }

    /// 便利建構：簡單欄位
    public static func simple(_ fieldName: String) -> MergeField {
        return MergeField(fieldName: fieldName)
    }

    /// 便利建構：帶前後文字的欄位
    public static func withContext(_ fieldName: String, before: String? = nil, after: String? = nil) -> MergeField {
        return MergeField(fieldName: fieldName, textBefore: before, textAfter: after)
    }
}

// MARK: - Nested Fields (巢狀欄位)

/// 巢狀欄位（欄位內包含欄位）
public struct NestedField {
    public var outerInstruction: String
    public var innerFields: [any FieldCode]
    public var cachedResult: String?

    /// 產生巢狀欄位 XML（使用特殊分隔符標記）
    func toNestedXML() -> String {
        var xml = ""
        xml += "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"

        // 外部指令的開頭部分
        let parts = outerInstruction.split(separator: "{", maxSplits: 1)
        if let firstPart = parts.first {
            xml += "<w:r><w:instrText xml:space=\"preserve\"> \(String(firstPart).xmlEscaped(.text))</w:instrText></w:r>"
        }

        // 插入內部欄位
        for innerField in innerFields {
            xml += innerField.toFieldXML()
        }

        // 外部指令的結尾部分（如果有）
        if parts.count > 1 {
            xml += "<w:r><w:instrText xml:space=\"preserve\">\(String(parts[1]).xmlEscaped(.text))</w:instrText></w:r>"
        }

        xml += "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
        xml += "<w:r><w:t>\((cachedResult ?? "").xmlEscaped(.text))</w:t></w:r>"
        xml += "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"
        return xml
    }
}

// MARK: - Field Collection

/// 欄位集合（用於管理文件中的所有欄位）
public struct FieldCollection {
    public var fields: [any FieldCode] = []

    /// 新增欄位
    mutating func addField(_ field: any FieldCode) {
        fields.append(field)
    }

    /// 新增 IF 欄位
    mutating func addIF(_ ifField: IFField) {
        fields.append(ifField)
    }

    /// 新增計算欄位
    mutating func addCalculation(_ calcField: CalculationField) {
        fields.append(calcField)
    }

    /// 新增日期時間欄位
    mutating func addDateTime(_ dateField: DateTimeField) {
        fields.append(dateField)
    }

    /// 新增文件資訊欄位
    mutating func addDocumentInfo(_ infoField: DocumentInfoField) {
        fields.append(infoField)
    }

    /// 新增參照欄位
    mutating func addReference(_ refField: ReferenceField) {
        fields.append(refField)
    }

    /// 新增序列欄位
    mutating func addSequence(_ seqField: SequenceField) {
        fields.append(seqField)
    }

    /// 新增合併欄位
    mutating func addMergeField(_ mergeField: MergeField) {
        fields.append(mergeField)
    }
}

// MARK: - Field Errors

/// 欄位錯誤
public enum FieldError: Error, LocalizedError {
    case invalidExpression(String)
    case bookmarkNotFound(String)
    case invalidFormat(String)
    case nestedFieldTooDeep
    case unsupportedFieldType(String)

    public var errorDescription: String? {
        switch self {
        case .invalidExpression(let expr):
            return "Invalid field expression: \(expr)"
        case .bookmarkNotFound(let name):
            return "Bookmark not found: \(name)"
        case .invalidFormat(let format):
            return "Invalid format string: \(format)"
        case .nestedFieldTooDeep:
            return "Nested fields exceed maximum depth"
        case .unsupportedFieldType(let type):
            return "Unsupported field type: \(type)"
        }
    }
}

// MARK: - Structured Document Tags (SDT) - Repeating Sections

/// SDT 類型
public enum SDTType: String {
    case richText = "richText"              // 富文本
    case plainText = "text"                 // 純文字
    case picture = "picture"                // 圖片
    case date = "date"                      // 日期
    case dropDownList = "dropDownList"      // 下拉選單
    case comboBox = "comboBox"              // 組合方塊
    case checkbox = "checkbox"              // 核取方塊
    case bibliography = "bibliography"       // 書目
    case citation = "citation"              // 引用
    case group = "group"                    // 群組
    case repeatingSection = "repeatingSection"  // 重複區段
    case repeatingSectionItem = "repeatingSectionItem"  // 重複區段項目
}

/// SDT 鎖定類型
public enum SDTLockType: String {
    case unlocked = ""                      // 未鎖定
    case sdtLocked = "sdtLocked"            // SDT 鎖定（無法刪除 SDT）
    case contentLocked = "contentLocked"    // 內容鎖定（無法編輯內容）
    case sdtContentLocked = "sdtContentLocked"  // 完全鎖定
}

/// 結構化文件標籤（SDT）基礎
public struct StructuredDocumentTag: Equatable {
    public var id: Int?                            // SDT 唯一 ID
    public var tag: String?                        // 標籤（用於識別）
    public var alias: String?                      // 顯示名稱
    public var type: SDTType                       // SDT 類型
    public var lockType: SDTLockType               // 鎖定類型
    public var placeholder: String?                // 佔位符提示文字
    public var isTemporary: Bool                   // 是否為暫時（編輯後移除 SDT）
    public var showAsHidden: Bool                  // 是否以隱藏框顯示

    public init(
        id: Int? = nil,
        tag: String? = nil,
        alias: String? = nil,
        type: SDTType = .richText,
        lockType: SDTLockType = .unlocked,
        placeholder: String? = nil,
        isTemporary: Bool = false,
        showAsHidden: Bool = false
    ) {
        self.id = id
        self.tag = tag
        self.alias = alias
        self.type = type
        self.lockType = lockType
        self.placeholder = placeholder
        self.isTemporary = isTemporary
        self.showAsHidden = showAsHidden
    }

    /// 產生 SDT 屬性 XML
    func toSdtPrXML() -> String {
        var xml = "<w:sdtPr>"

        if let id = id {
            xml += "<w:id w:val=\"\(id)\"/>"
        }
        if let tag = tag {
            xml += "<w:tag w:val=\"\(escapeXML(tag))\"/>"
        }
        if let alias = alias {
            xml += "<w:alias w:val=\"\(escapeXML(alias))\"/>"
        }

        // 鎖定設定
        if lockType != .unlocked {
            xml += "<w:lock w:val=\"\(lockType.rawValue)\"/>"
        }

        // 佔位符
        if let placeholder = placeholder {
            xml += """
            <w:placeholder>
                <w:docPart w:val="\(escapeXML(placeholder))"/>
            </w:placeholder>
            <w:showingPlcHdr/>
            """
        }

        // 暫時標記
        if isTemporary {
            xml += "<w:temporary/>"
        }

        // 類型特定標記
        switch type {
        case .richText:
            break  // 預設，不需要額外標記
        case .plainText:
            xml += "<w:text/>"
        case .picture:
            xml += "<w:picture/>"
        case .date:
            xml += "<w:date/>"
        case .dropDownList:
            xml += "<w:dropDownList/>"
        case .comboBox:
            xml += "<w:comboBox/>"
        case .checkbox:
            xml += "<w14:checkbox xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"/>"
        case .bibliography:
            xml += "<w:bibliography/>"
        case .citation:
            xml += "<w:citation/>"
        case .group:
            xml += "<w:group/>"
        case .repeatingSection:
            xml += "<w15:repeatingSection xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\"/>"
        case .repeatingSectionItem:
            xml += "<w15:repeatingSectionItem xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\"/>"
        }

        xml += "</w:sdtPr>"
        return xml
    }

    private func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

// MARK: - Repeating Section (重複區段)

/// 重複區段
public struct RepeatingSection {
    public var sdt: StructuredDocumentTag
    public var items: [RepeatingSectionItem]       // 重複項目列表
    public var allowInsertDeleteSections: Bool     // 允許插入/刪除區段
    public var sectionTitle: String?               // 區段標題（顯示在 UI）

    public init(
        tag: String? = nil,
        alias: String? = nil,
        items: [RepeatingSectionItem] = [],
        allowInsertDeleteSections: Bool = true,
        sectionTitle: String? = nil
    ) {
        self.sdt = StructuredDocumentTag(
            tag: tag,
            alias: alias,
            type: .repeatingSection
        )
        self.items = items
        self.allowInsertDeleteSections = allowInsertDeleteSections
        self.sectionTitle = sectionTitle
    }

    /// 新增項目
    mutating func addItem(_ item: RepeatingSectionItem) {
        items.append(item)
    }

    /// 新增空白項目
    mutating func addEmptyItem(content: String = "") {
        let item = RepeatingSectionItem(content: content)
        items.append(item)
    }

    /// 更新指定索引位置的項目內容（純文字）
    ///
    /// - Parameters:
    ///   - atIndex: 項目的零基索引
    ///   - newText: 新的項目文字
    /// - Throws: `WordError.repeatingSectionItemOutOfBounds` 若索引超出範圍
    public mutating func updateItem(atIndex index: Int, newText: String) throws {
        guard index >= 0 && index < items.count else {
            throw WordError.repeatingSectionItemOutOfBounds(index: index, count: items.count)
        }
        items[index].content = newText
    }

    /// 產生完整的重複區段 XML
    public func toXML() -> String {
        var xml = "<w:sdt>"

        // SDT 屬性
        xml += "<w:sdtPr>"
        // v0.15.1+ (#44 Phase 6.4): emit <w:id> so MCP layer can locate
        // the repeating section by id for list / update operations.
        if let id = sdt.id {
            xml += "<w:id w:val=\"\(id)\"/>"
        }
        if let tag = sdt.tag {
            xml += "<w:tag w:val=\"\(escapeXML(tag))\"/>"
        }
        if let alias = sdt.alias {
            xml += "<w:alias w:val=\"\(escapeXML(alias))\"/>"
        }

        // 重複區段設定（attribute form 如 spec: w15:allowInsertDeleteSections="0|1"）
        let allowValue = allowInsertDeleteSections ? "1" : "0"
        xml += "<w15:repeatingSection xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" w15:allowInsertDeleteSections=\"\(allowValue)\">"
        if let title = sectionTitle {
            xml += "<w15:sectionTitle w15:val=\"\(escapeXML(title))\"/>"
        }
        xml += "</w15:repeatingSection>"
        xml += "</w:sdtPr>"

        // SDT 結束標籤屬性
        xml += "<w:sdtEndPr/>"

        // SDT 內容
        xml += "<w:sdtContent>"
        for item in items {
            xml += item.toXML()
        }
        xml += "</w:sdtContent>"

        xml += "</w:sdt>"
        return xml
    }

    private func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

/// 重複區段項目
public struct RepeatingSectionItem {
    public var sdt: StructuredDocumentTag
    public var content: String                     // 項目內容（可以是段落 XML）
    public var paragraphs: [Paragraph]?            // 可選：使用 Paragraph 結構
    public var tableRows: [TableRow]?              // 可選：用於表格行重複

    public init(
        tag: String? = nil,
        content: String = "",
        paragraphs: [Paragraph]? = nil,
        tableRows: [TableRow]? = nil
    ) {
        self.sdt = StructuredDocumentTag(
            tag: tag,
            type: .repeatingSectionItem
        )
        self.content = content
        self.paragraphs = paragraphs
        self.tableRows = tableRows
    }

    /// 產生重複區段項目 XML
    func toXML() -> String {
        var xml = "<w:sdt>"

        // SDT 屬性
        xml += "<w:sdtPr>"
        if let tag = sdt.tag {
            xml += "<w:tag w:val=\"\(escapeXML(tag))\"/>"
        }
        xml += "<w15:repeatingSectionItem xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\"/>"
        xml += "</w:sdtPr>"

        // SDT 內容
        xml += "<w:sdtContent>"

        // 優先使用 paragraphs
        if let paragraphs = paragraphs {
            for para in paragraphs {
                xml += para.toXML()
            }
        }
        // 然後檢查 tableRows
        else if let rows = tableRows {
            for row in rows {
                xml += row.toXML()
            }
        }
        // 最後使用簡單內容
        else if !content.isEmpty {
            xml += "<w:p><w:r><w:t>\(escapeXML(content))</w:t></w:r></w:p>"
        }

        xml += "</w:sdtContent>"
        xml += "</w:sdt>"
        return xml
    }

    private func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

// MARK: - Content Control (內容控制項)

/// 內容控制項（通用 SDT 包裝）
public struct ContentControl: Equatable {
    /// PsychQuant/ooxml-swift#133: which body block this value was read as
    /// (stamped by `DocxReader`, carried by copies). Not part of `==`.
    internal var bodySourceIdentity = BodySourceIdentity()
    public var sdt: StructuredDocumentTag
    public var content: String                     // 內容 XML 或純文字
    public var children: [ContentControl]          // 巢狀子 SDT（Group / RepeatingSection 常用）
    public var parentSdtId: Int?                   // 所屬父 SDT 的 id；頂層 SDT 為 nil

    /// v0.19.4+ (#56 R3-NEW-2): source-document order index for paragraph-level
    /// `<w:sdt>` participation in `Paragraph.toXMLSortedByPosition`. Default 0
    /// for ContentControls created via the API (those keep the legacy
    /// post-content emit at end-of-paragraph). Reader-populated SDTs receive
    /// the parent paragraph's `childPosition` so they round-trip in source
    /// order between sibling runs / hyperlinks / markers. Implements design
    /// Decision: Add `position: Int` to `ContentControl`.
    /// `nil` = "append at emit time" per F6 (PsychQuant/ooxml-swift#5).
    public var position: Int?

    /// PsychQuant/ooxml-swift#290: where `children` sit in `content`. For
    /// `Paragraph.inlineFragments()`; not written.
    @EqualityIgnored internal var contentOrder: ContentControlOrder?

    public init(
        sdt: StructuredDocumentTag,
        content: String,
        children: [ContentControl] = [],
        parentSdtId: Int? = nil,
        position: Int? = nil
    ) {
        self.sdt = sdt
        self.content = content
        self.children = children
        self.parentSdtId = parentSdtId
        self.position = position
    }

    /// 建立富文本控制項
    public static func richText(tag: String, alias: String, content: String, placeholder: String? = nil) -> ContentControl {
        return ContentControl(
            sdt: StructuredDocumentTag(
                tag: tag,
                alias: alias,
                type: .richText,
                placeholder: placeholder
            ),
            content: content
        )
    }

    /// 建立純文字控制項
    public static func plainText(tag: String, alias: String, content: String, placeholder: String? = nil) -> ContentControl {
        return ContentControl(
            sdt: StructuredDocumentTag(
                tag: tag,
                alias: alias,
                type: .plainText,
                placeholder: placeholder
            ),
            content: content
        )
    }

    /// 建立日期控制項
    public static func date(tag: String, alias: String, dateFormat: String = "yyyy/M/d", placeholder: String? = nil) -> ContentControl {
        return ContentControl(
            sdt: StructuredDocumentTag(
                tag: tag,
                alias: alias,
                type: .date,
                placeholder: placeholder
            ),
            content: ""
        )
    }

    /// 建立圖片控制項
    public static func picture(tag: String, alias: String) -> ContentControl {
        return ContentControl(
            sdt: StructuredDocumentTag(
                tag: tag,
                alias: alias,
                type: .picture
            ),
            content: ""
        )
    }

    /// The control as a block of the body: text and nothing become a paragraph.
    public func toXML() -> String {
        xml(content: { Self.isXML($0) ? $0 : "<w:p>\(Self.run($0))</w:p>" }, child: { $0.toXML() })
    }

    /// The control as part of a paragraph, where `w:sdtContent` holds runs and
    /// never `w:p` (#301). Of paragraphs in `content` the runs are written.
    func toInlineXML() -> String {
        xml(content: { Self.isXML($0) ? SDTContentLevel.inline($0) : Self.run($0) }, child: { $0.toInlineXML() })
    }

    /// Whether `content` is XML; anything else is text. What starts with `<w:`
    /// always is, so that a broken fragment is reported when the document is
    /// saved. With another prefix (`m:`, `mc:`) it also has to parse:
    /// `<mailto:a@b.com>` is text.
    static func isXML(_ content: String) -> Bool {
        let start = content.unicodeScalars.drop { $0.isXMLWhitespace }
        if start.starts(with: "<w:".unicodeScalars) { return true }
        return start.first == "<" && SDTContentLevel.startsWithPrefixedElement(content)
    }

    private static func run(_ text: String) -> String {
        "<w:r><w:t\(text.isEmpty ? "" : " xml:space=\"preserve\"")>\(text.xmlEscaped(.text))</w:t></w:r>"
    }

    private func xml(content body: (String) -> String, child: (ContentControl) -> String) -> String {
        var xml = "<w:sdt>"
        xml += sdt.toSdtPrXML()
        xml += "<w:sdtContent>"
        if let order = contentOrder, order.describes(self) {
            // As in the source: nested controls where they stood (#302).
            for (index, piece) in order.pieces.enumerated() {
                if !piece.isEmpty { xml += body(piece) }
                if index < children.count { xml += child(children[index]) }
            }
        } else {
            if !content.isEmpty || children.isEmpty { xml += body(content) }
            // 巢狀 SDT 依插入順序附加在 content 之後
            for control in children { xml += child(control) }
        }
        xml += "</w:sdtContent>"
        xml += "</w:sdt>"
        return xml
    }
}

/// Fits the content of a `w:sdt` to where the control stands (#301).
enum SDTContentLevel {
    private static let blocks: Set<String> = ["p", "tbl", "altChunk", "customXml", "sdt"]

    /// `fragment` without its paragraphs: their content, a line break between
    /// one and the next. A fragment that holds none, or does not parse, comes
    /// back as it is. So do the paragraphs of a table, which stay in it.
    static func inline(_ fragment: String) -> String {
        guard let (elements, bytes) = topLevel(of: fragment), elements.contains(where: holdsParagraph) else {
            return fragment
        }
        var out = Data()
        appendInline(elements, in: bytes, to: &out)
        return String(decoding: out, as: UTF8.self)
    }

    private static func appendInline(_ elements: [XmlNode], in bytes: Data, to out: inout Data) {
        var afterParagraph = false
        for element in elements {
            guard let range = element.sourceRange else { continue }
            guard holdsParagraph(element) else {
                out += bytes[range]
                continue
            }
            // No run may stand between the branches of `mc:AlternateContent`.
            if !["Choice", "Fallback"].contains(element.localName) {
                if afterParagraph { out += Data("<w:r><w:br/></w:r>".utf8) }
                afterParagraph = true
            }
            if isWord(element, "p") {
                for node in element.children where !isWord(node, "pPr") {
                    append(node, of: element, in: bytes, to: &out)
                }
            } else {
                let inner = element.children.compactMap(\.sourceRange)
                guard let first = inner.first, let last = inner.last else { continue }
                out += bytes[range.lowerBound..<first.lowerBound]
                appendInline(element.children.filter { $0.kind == .element }, in: bytes, to: &out)
                out += bytes[last.upperBound..<range.upperBound]
            }
        }
    }

    /// A paragraph, or one of the wrappers that may hold runs as well as
    /// blocks (closed list) with a paragraph in it.
    private static func holdsParagraph(_ node: XmlNode) -> Bool {
        if isWord(node, "p") { return true }
        let wrappers = node.prefix == "w" ? ["sdt", "sdtContent", "customXml"] : ["AlternateContent", "Choice", "Fallback"]
        return wrappers.contains(node.localName) && node.children.contains { $0.kind == .element && holdsParagraph($0) }
    }

    /// Writes `node` with the namespaces that `parent`, which is left out,
    /// declared for it.
    private static func append(_ node: XmlNode, of parent: XmlNode, in bytes: Data, to out: inout Data) {
        guard let range = node.sourceRange else { return }
        guard node.kind == .element else { return out += bytes[range] }
        let declarations = parent.attributes.filter { attribute in
            (attribute.prefix == "xmlns" || (attribute.prefix == nil && attribute.localName == "xmlns"))
                && !node.attributes.contains { $0.prefix == attribute.prefix && $0.localName == attribute.localName }
        }.map { " \($0.prefix.map { $0 + ":" } ?? "")\($0.localName)=\"\(escapeXMLAttribute($0.value))\"" }.joined()
        let nameEnd = range.lowerBound + 1 + (node.prefix.map { $0.utf8.count + 1 } ?? 0) + node.localName.utf8.count
        out += bytes[range.lowerBound..<nameEnd] + Data(declarations.utf8) + bytes[nameEnd..<range.upperBound]
    }

    /// `fragment` with a paragraph around whatever may not stand among blocks,
    /// and one paragraph when it has no element at all.
    static func block(_ fragment: String) -> String {
        guard let (elements, bytes) = topLevel(of: fragment) else { return fragment }
        guard elements.contains(where: isBlock) else { return "<w:p>\(fragment)</w:p>" }
        guard !elements.allSatisfy({ isBlock($0) || isMarker($0) }) else { return fragment }
        var out = Data()
        var isOpen = false
        for element in elements {
            guard let range = element.sourceRange else { continue }
            if isBlock(element) == isOpen, !isMarker(element) {
                out += Data((isOpen ? "</w:p>" : "<w:p>").utf8)
                isOpen.toggle()
            }
            out += bytes[range]
        }
        if isOpen { out += Data("</w:p>".utf8) }
        return String(decoding: out, as: UTF8.self)
    }

    /// The top-level elements of `fragment`, each as written.
    static func elements(of fragment: String) -> [String]? {
        guard let (elements, bytes) = topLevel(of: fragment) else { return nil }
        return elements.compactMap(\.sourceRange).map { String(decoding: bytes[$0], as: UTF8.self) }
    }

    static func startsWithPrefixedElement(_ fragment: String) -> Bool {
        topLevel(of: fragment)?.elements.first?.prefix != nil
    }

    /// Whether `fragment` holds comments or processing instructions and
    /// nothing else that shows.
    static func isOnlyComments(_ fragment: String) -> Bool {
        guard let children = try? XmlTreeReader.parse(Data("<x>\(fragment)</x>".utf8)).root.children,
              children.contains(where: { $0.kind != .text }) else { return false }
        return children.allSatisfy {
            $0.kind != .element
                && ($0.kind != .text || $0.textContent.unicodeScalars.allSatisfy(\.isXMLWhitespace))
        }
    }

    private static func isBlock(_ node: XmlNode) -> Bool {
        if node.prefix == "w" { return blocks.contains(node.localName) }
        // `mc:AlternateContent` is what its branches hold.
        return node.localName == "AlternateContent"
            && node.children.contains { $0.children.contains { $0.kind == .element && isBlock($0) } }
    }

    /// Range markers may stand among blocks and among runs.
    private static func isMarker(_ node: XmlNode) -> Bool {
        let name = node.localName
        return node.prefix == "w" && (name.hasSuffix("RangeStart") || name.hasSuffix("RangeEnd")
            || ["bookmarkStart", "bookmarkEnd", "permStart", "permEnd", "proofErr"].contains(name))
    }

    private static func isWord(_ node: XmlNode, _ name: String) -> Bool {
        node.kind == .element && node.prefix == "w" && node.localName == name
    }

    private static func topLevel(of fragment: String) -> (elements: [XmlNode], bytes: Data)? {
        let bytes = Data("<x>\(fragment)</x>".utf8)
        guard let root = try? XmlTreeReader.parse(bytes).root else { return nil }
        return (root.children.filter { $0.kind == .element }, bytes)
    }
}

// MARK: - Data Binding (資料繫結)

/// 資料繫結（用於將 SDT 繫結到自訂 XML 部分）
public struct DataBinding {
    public var prefixMappings: String?             // XML 命名空間前綴對應
    public var xpath: String                       // XPath 表達式
    public var storeItemID: String?                // 自訂 XML 部分的 ID

    public init(xpath: String, storeItemID: String? = nil, prefixMappings: String? = nil) {
        self.xpath = xpath
        self.storeItemID = storeItemID
        self.prefixMappings = prefixMappings
    }

    /// 產生資料繫結 XML
    func toXML() -> String {
        var attrs: [String] = []

        if let prefixMappings = prefixMappings {
            attrs.append("w:prefixMappings=\"\(escapeXML(prefixMappings))\"")
        }
        attrs.append("w:xpath=\"\(escapeXML(xpath))\"")
        if let storeItemID = storeItemID {
            attrs.append("w:storeItemID=\"\(escapeXML(storeItemID))\"")
        }

        return "<w:dataBinding \(attrs.joined(separator: " "))/>"
    }

    private func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

/// 帶資料繫結的內容控制項
public struct BoundContentControl {
    public var sdt: StructuredDocumentTag
    public var dataBinding: DataBinding
    public var content: String

    /// 產生帶繫結的控制項 XML
    func toXML() -> String {
        var xml = "<w:sdt>"

        // SDT 屬性
        xml += "<w:sdtPr>"
        if let id = sdt.id {
            xml += "<w:id w:val=\"\(id)\"/>"
        }
        if let tag = sdt.tag {
            xml += "<w:tag w:val=\"\(escapeXML(tag))\"/>"
        }
        if let alias = sdt.alias {
            xml += "<w:alias w:val=\"\(escapeXML(alias))\"/>"
        }

        // 類型
        switch sdt.type {
        case .plainText:
            xml += "<w:text/>"
        case .date:
            xml += "<w:date/>"
        default:
            break
        }

        // 資料繫結
        xml += dataBinding.toXML()

        xml += "</w:sdtPr>"

        // 內容
        xml += "<w:sdtContent>"
        if content.hasPrefix("<w:") {
            xml += content
        } else if !content.isEmpty {
            xml += "<w:r><w:t>\(escapeXML(content))</w:t></w:r>"
        }
        xml += "</w:sdtContent>"

        xml += "</w:sdt>"
        return xml
    }

    private func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

// MARK: - SDT Collection

/// SDT 集合（用於管理文件中的所有內容控制項）
public struct SDTCollection {
    public var contentControls: [ContentControl] = []
    public var repeatingSections: [RepeatingSection] = []
    public var boundControls: [BoundContentControl] = []

    private var nextId: Int = 1

    /// 取得下一個 ID
    mutating func getNextId() -> Int {
        let id = nextId
        nextId += 1
        return id
    }

    /// 新增內容控制項
    mutating func addContentControl(_ control: ContentControl) {
        contentControls.append(control)
    }

    /// 新增重複區段
    mutating func addRepeatingSection(_ section: RepeatingSection) {
        repeatingSections.append(section)
    }

    /// 新增帶繫結的控制項
    mutating func addBoundControl(_ control: BoundContentControl) {
        boundControls.append(control)
    }

    /// 建立簡單的重複區段（用於列表項目）
    mutating func createSimpleRepeatingSection(tag: String, items: [String]) -> RepeatingSection {
        var section = RepeatingSection(tag: tag, alias: tag)
        for item in items {
            section.addEmptyItem(content: item)
        }
        repeatingSections.append(section)
        return section
    }
}

// MARK: - SDT Error

/// SDT 錯誤
public enum SDTError: Error, LocalizedError {
    case invalidType(String)
    case contentNotAllowed(SDTType)
    case dataBindingFailed(String)
    case repeatingSectionEmpty
    case lockViolation

    public var errorDescription: String? {
        switch self {
        case .invalidType(let type):
            return "Invalid SDT type: \(type)"
        case .contentNotAllowed(let type):
            return "Content not allowed for SDT type: \(type)"
        case .dataBindingFailed(let reason):
            return "Data binding failed: \(reason)"
        case .repeatingSectionEmpty:
            return "Repeating section must have at least one item"
        case .lockViolation:
            return "Cannot modify locked content control"
        }
    }
}
