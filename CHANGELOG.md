# Changelog

All notable changes to ooxml-swift will be documented in this file.

## Skipped versions

- **v0.19.4** (never tagged) — The R3 stack-completion content originally targeted v0.19.4. After the round-3 fix landed, the round-4 6-AI verify (https://github.com/PsychQuant/che-word-mcp/issues/56#issuecomment-4321562429) returned BLOCK with 6 new P0 + 7 P1 findings (walker-asymmetry follow-ups, `position == 0` sentinel collision, attribute-escape sweep gap, block-level SDT typed-Revision propagation, container-symmetric `replaceText`, container `<w:tbl>` parser drop). v0.19.4 was held back. v0.19.5 ships the R3 stack content (preserved verbatim below) **plus** the R5 stack-completion fixes (6 P0 + 5 P1, additive — no breaking change versus the v0.19.4 contract). No v0.19.4 git tag, no v0.19.4 GitHub Release.

## [Unreleased]

### Added

- **`updateAllFields(onStaleResult:)`：呼叫端可以知道哪些 SEQ 沒有更新**（#56）— 文件留著舊的編號。以前只在 standard error 印警告，呼叫端無法和「沒有這種欄位」分辨。`StaleFieldResult` 帶有序列名稱、欄位指令、說明文字，以及這個欄位有沒有計數（`isCounted`）。
  - 在原樣保留的內容裡的 SEQ（例如儲存格裡的區塊內容控制項，含 `w:fldSimple` 寫法；超連結與行內內容控制項裡的 `w:fldSimple`、追蹤插入包住的欄位也一樣）沒有計數，以前完全沒有回報。
  - 不傳這個參數時照舊印警告。
- **`WordDocument.deleteHeader(id:)` 與 `deleteFooter(id:)`**（PsychQuant/che-word-mcp#303）— 依 relationship id 刪除頁首或頁尾，並移除所有指向它的 `w:headerReference`／`w:footerReference`：文件最後一節的三種類型、段落結束的各節，以及內容控制項裡的段落。存檔時 part 與它的關係檔一起離開封裝，`[Content_Types].xml` 與 rels 不再列它；另一個關係還在用同一個 part 時，part 留著。找不到 id 時拒絕，文件不變。
  - 某一節少了某種參照時，顯示前一節的頁首或頁尾，這是格式本身的規則。
  - **行為改變**：呼叫端直接從 `headers`／`footers` 移除項目時，存檔也會刪掉那個 part 檔。以前檔案留在封裝裡，沒有內容類型宣告。
- **文字取代可以忽略數學上下標，兩個方向都比對得到**（#208）— `ReplaceOptions.mathScriptInsensitive`（`init` 的最後一個參數，預設 `false`）。兩邊都轉換後再比對，所以 `H₀` 與 `H0` 互相找得到；比對到的位置換算回原文，取代的是原文的整個字，含它的附加符號。跨 run 的格式規則與一般取代相同（#193），行內內容控制項與公式邊界的拒絕也適用。正規表示式不受這個選項影響。
- **`InsertLocationError` 有可讀的錯誤說明**（#20）— 符合 `LocalizedError`，`localizedDescription` 說出哪個索引、圖片 id 或文字找不到，與 `CommentError`、`FootnoteError` 一致。
- **DocxForm：替沒有 `w14:paraId` 的段落補上編號**（PsychQuant/macdoc#373）— `FormParagraphIds.countMissing(documentXML:)` 回報有幾個段落沒有編號（`FormClassifier.classify` 不列出它們），`FormParagraphIds.fill(documentXML:avoiding:)` 補上。只改這些段落的開始標籤，以及根元素需要的 `w14` 宣告與 `mc:Ignorable`；同一份輸入每次得到相同的編號。`avoiding` 放其他 part 已用的編號。
- **可以在 Linux 上編譯與測試**（#289）— `OOXMLSwift` 在 Linux 用 swift-crypto 取代 CryptoKit；macOS 的相依套件不變。CI 現在在 macOS 與 Linux 都實際執行測試，以前只在 macOS 編譯（#235）。
  - Linux 的 Foundation 有幾處和 macOS 不同，會無聲讀錯、刪檔或當掉，都改成兩邊一致：`XMLParser.parse()` 對中途截斷的 XML 回報成功；`attribute(forName:)` 找不到預設命名空間元素的屬性；`localName`、`prefix`、`uri` 對沒有前綴的節點會讀到無效的記憶體；`replaceItemAt` 失敗時會刪掉既有的檔案。
  - 套件裡的 `XMLElement` 在 Linux 是 `FoundationXML` 的型別；`OOXMLSwift` 與 `DocxForm` 會再匯出這個模組，呼叫端不必自己匯入。
  - 已知差異：Linux 的 reader 接受沒有宣告的命名空間前綴，macOS 會拒絕。
- **腳本的 slot 值可以由呼叫端提供**（PsychQuant/macdoc#328）— `ScriptImporter.parse(source:slotValues:)` 與 `scriptPipelineExecute` 新增的最後一個參數 `slotValues: [String: SlotValue]`（預設空）。`SlotValue` 是一個字串或一個字串清單，可以直接寫字面值：`["title": "…", "body": ["…", "…"]]`。
  - 給了的 slot 用給的值，其餘用腳本呼叫處的值；三種 slot 形式都適用，值的限制與呼叫處相同。值是文字，不是 Swift 原始碼，不用跳脫。
  - 腳本沒有宣告的名稱以新的 `ScriptPipelineError.unknownSlotNames` 拒絕，一次列出全部名稱，不寫出檔案；型別不符是 `ScriptPipelineError.wrongSlotValueType`。`TranscodeError` 沒有新增 case。
- **slot 可以只取代標籤之後的文字**（PsychQuant/macdoc#326）— `SlotDesignation(name:paraId:after:)`，腳本寫成 `// @slot-raw-after <name> <paraId> "<標籤>"`。只適用整份帶在 raw channel 的 `word/document.xml`。
  - 標籤以前（含標籤）的內容逐位元組不變，包括 tab、符號與格式；標籤結束在 run 中間時，那個 run 在該處分開。
  - 標籤必須剛好出現一次，可以跨 run。空標籤、找不到、出現多次，或結束在超連結、內容控制項、追蹤修訂、文字方塊、欄位裡，或標籤之後有跨段落的欄位時拒絕；匯入時再檢查一次。
  - 之後的內容換成一個 run，格式依整段替換的同一套規則，只在被取代的範圍裡挑。書籤、註解範圍等成對標記與註解引用保留在新文字後面。
- **slot 可以是清單，每個元素一個段落**（PsychQuant/macdoc#327）— `SlotDesignation(name:paraId:isList:)`，參數型別寫 `[String]`，呼叫處寫單行陣列，指示行是 `// @slot-raw-list <name> <paraId>`。範圍同上。
  - 第一個元素填進指定的段落，其餘在它後面各成一段，段落與文字格式相同；不複製編號、分頁、分節符與修訂記號。段落帶分節符時，分節符移到最後一段。
  - 新段落的 `w14:paraId` 由錨點與序號算出，同一份腳本每次相同，且不與任何 part 裡的重複。
  - 空陣列與 `[""]` 同義。只有一個元素且等於原文時，一個位元組都不動。
- **腳本可以參照範本檔，不內嵌它的內容**（PsychQuant/macdoc#329）— `ScriptExporter.exportTemplateReference(template:templatePath:slots:)` 寫出一行 `// @template <相對路徑> sha256=<雜湊>`，取代所有 `carryPart`。
  - `scriptPipelineExecute` 以腳本所在的資料夾找範本，範本要在這個資料夾或它的子資料夾裡；路徑含 `..` 時匯出與執行都拒絕，所以腳本的內容不能讀到、也不能探測別處的檔案。檔案不在、雜湊不符（`ScriptPipelineError.templateChanged`）或輸出路徑就是範本（`outputIsTemplate`，`overwrite` 也一樣）時拒絕，不寫出檔案。
  - 這種腳本不能再有自己的操作或段落。直接呼叫 `ScriptImporter.parse(source:)` 會被拒絕，要改用 `parse(source:slotValues:templateLoader:)`。
  - 另新增 `RawPartChannel.readAllParts(from: Data)`。
- **DocxForm：回報刪除後失去錨點的註解**（PsychQuant/macdoc#262）— `FormResult.commentsWithoutAnchor` 列出範圍標記與引用都被刪掉的註解 id，`commentsWithoutRange` 列出只剩引用的註解 id，都依第一次出現的順序。註解的內容仍留在 `word/comments.xml`：這個函式庫照舊只改 `word/document.xml`。
- **DocxForm：可以原地勾選段落裡的方框**（PsychQuant/macdoc#259、PsychQuant/macdoc#330）— 新增 `BoxTick(paragraphId:ordinal:)` 與 `FormPlan.boxTicks`（`init` 的最後一個參數，預設空）。勾選只換那一個字元：□ 變 ■、☐ 變 ☑，其他 run、格式與文字都不動，方框與標籤字級不同時各自保留。用 slot 填 `■` 會把整段收成一個 run，標籤會變成方框的字級。
  - 編號從 1 起算，段落裡所有方框（已勾的也算）依文件順序一起數，所以同一格的編號不會因為前面勾了沒而改變。省略編號時，段落必須剛好只有一個未勾的方框。
  - 段落沒有方框、編號超出範圍、指到已勾的方框，都以 `FormError.cannotTickBox` 拒絕，不寫出任何內容。方框屬於核取方塊內容控制項（`w14:checkbox`）或在 `mc:AlternateContent` 裡時也拒絕：只換字元會和 Word 記錄的狀態或實際顯示的版本不一致。
  - `<w:t>` 裡用字元參照（`&#9633;`）或 CDATA 寫的方框也能勾，同樣只換那一個字元。`mc:AlternateContent` 裡的方框每個版本各算一個。
  - 操作順序為 field、tick-list、tick、insert、checkbox-font、remove、truncate。
  - `FormError` 多了一個 case；對它寫窮舉 `switch` 的呼叫端要補上。
  - **行為改變**：段落自己的 `<w:sym>` 是 Wingdings 的 `F06F`（空方框）或 `F0FE`（已勾）時，`FormClassifier` 把它列為 `checkbox-line`，以前是 `table-field` 或 `body`。只認這兩個碼位，其他字型與碼位照舊。勾選時 `F06F` 換成 `F0FE`；`checkboxFont` 不改這種方框的字型，因為換了字型碼位就失去意義。
  - 被追蹤修訂刪除（`w:del`）或移走（`w:moveFrom`）的方框不算：不編號、不能勾，也不讓段落列為 `checkbox-line`（移走的方框字元以前會算）。
- **`<w:rFonts>` 帶 `w:cs` 的文件可以升級成 typed 腳本，不再整份落 raw**（#260）：reverse 讀到 run 或段落標記的 `<w:rFonts>` 帶 `w:cs`（或 `w:cstheme`）時，原本以 `rFonts-attr` 放棄整個 `word/document.xml`。typed model 的 writer 設字型時寫出的正是四個屬性都有的 `<w:rFonts w:ascii=… w:hAnsi=… w:eastAsia=… w:cs=…/>`，所以 che-word-mcp 自己產生、只設過字型的文件，匯出的腳本只剩一行 JSON。
  - `RunPayload` 新增三個選填欄位：`fontCs`（`w:cs`）、`fontCsTheme`（`w:cstheme`）、`fontAttributeOrder`（`<w:rFonts>` 屬性在來源裡的順序）。三者都放在 `init` 參數的最後、預設 `nil`，既有呼叫端不必改。
  - 只加欄位不夠：typed writer 的屬性順序是 `ascii hAnsi eastAsia cs`，reducer 固定寫 `ascii eastAsia hAnsi …`（Word 的順序），重建後位元組不同，文件會改以 `byte-mismatch` 落 raw。所以 reverse 在來源順序與 reducer 的固定順序不同時，把來源順序記進 `fontAttributeOrder`，reducer 照這個順序寫回；順序相同時不記。
  - reducer 的固定順序改為 `ascii eastAsia hAnsi cs hint asciiTheme eastAsiaTheme hAnsiTheme cstheme`：原有七個屬性的相對順序不變，`cs` 放在 `hAnsi` 之後（Word 的位置），`cstheme` 放在最後。不帶 `w:cs`、順序本來就相符的文件，payload、腳本與重建出的位元組都和以前相同；舊的腳本與 JSONL 沒有這三個 key，照常解碼。
  - **反方向不相容**：帶這三個 key 的腳本與 JSONL，要用含這項變更的版本執行才不會遺失內容。3.22.0 以前的版本不認得這些 key、會直接略過而不報錯，寫出的文件少了 `w:cs`／`w:cstheme`，`<w:rFonts>` 的屬性順序也會改變；執行時帶 `verifyAgainst` 才會以位元組不符擋下。匯出與執行可能是不同版本的程式（macdoc 與 che-word-mcp 分開發布），兩邊都要更新。
  - `fontAttributeOrder` 只決定順序：清單沒列到但有值的屬性仍會寫出（接在後面、依固定順序），清單裡沒有值的、不認得的、重複的名稱不產生任何屬性。
  - **行為改變**：`<w:rFonts>` 屬性順序和 reducer 不同、但不帶 `w:cs` 的文件（例如 `ascii hAnsi eastAsia`），以前是 `byte-mismatch`，現在也會升級。
  - 範圍：記錄的只有 `<w:rFonts>` 的屬性順序，`<w:rPr>` 子元素的順序仍須與 reducer 相同。九個屬性以外的 `<w:rFonts>` 屬性照舊以 `rFonts-attr` 落 raw。`appendParagraph` 的 op 快速路徑沒有改：帶 `rFonts.cs` 或 `rFonts.csTheme` 的 run 仍走 typed 路徑，寫出的位元組與以前相同。
- **`DocxForm`：`FormComparison.compare` 比對兩份填好的同一張表**（macdoc#333）。同一層的表格依文字相同的儲存格與格線配對並維持順序，巢狀表格在配對到的儲存格裡各自配對；找不到對應的表回報為只有一份有。儲存格依格線位置配對，回報文字（含清單項目符號、舊式核取方塊與下拉欄位的狀態）、`w:highlight`、`w:shd`、`w:sym` 的字型、垂直合併延續格裡的文字，以及 `docProps/core.xml` 作者與最後修改者的不同；兩份都有的內容不列出，追蹤修訂刪除或移走的文字不算。列數、欄數或合併方式不同的表、格線無法判讀的表各只回報一次，不逐格比。表格以外的段落、文字方塊、圖片、自動編號、字色、底線、刪除線、整段或整格的底色，以及來自樣式的螢光與底色都不比。主文件的根元素不是 `w:document` 時丟出 `FormComparisonError`。只讀，不寫任何檔案。
- **`Paragraph.inlineFragments(showing:)`：把段落展開成依來源順序的片段，只供讀取**（#290）。typed model 把行內內容依種類分開存，同一個 run 裡的文字也接成一段，所以 `a<w:br/>bc` 和 `ab<w:br/>c` 讀起來一樣；含有 run 以外內容的 `w:ins`（例如別人在插入的文字裡又刪了字）整段留在 raw XML，從 `runs` 取文字會漏掉。
  - 片段種類：文字、換行／分頁／分欄、定位字元、符號、公式、圖片、註腳與註解標記、欄位代碼。讀不懂的元素以 `.unsupported(name:xml:)` 列出，不會無聲略過；圖表、形狀、文字方塊與群組也是，即使裡面有圖片。沒有內容的標記（書籤、`w:proofErr` 等）不列，名單寫在 API 文件裡。
  - 每個片段帶 run 的格式、外層的超連結／欄位／內容控制項／注音，以及由外到內的修訂（種類、作者、日期、id）。
  - `semantic`：呼叫端標在 run 上的 `Run.semantic`（例如行內程式碼），只放在文字片段。
  - `RevisionView`：`.accepted`（全部接受）、`.original`（全部拒絕）、`.all`。追蹤的格式變更不套用。
  - `Paragraph.markRevisions` 與 `isMarkVisible(in:)`：段落標記本身的修訂。段落標記被刪除時，內容接到下一段。
  - `[BodyChild].blocks(showing:)`：依指定的修訂檢視列出段落與表格，標記不在該檢視裡的段落接到下一段（`BodyBlock`），中間夾著書籤或註解範圍的標記時也一樣。表格列的插入與刪除不套用。
  - raw XML 裡只有空白的 `w:t` 會還原（#249）。
  - 讀檔時多記下 run、`w:fldSimple`、巢狀內容控制項的子元素順序。這些紀錄不參與 `==`，也不寫出；對應的內容被改過之後就不再使用。寫檔與接受／拒絕修訂的行為不變。
- **`DocxForm`：回報缺少的段落 ID、字級推定的依據，並可預覽表格選取**（macdoc#373、#374、#375）。`classify` 的順序與回傳型別不變。
  - `FormClassifier.classificationReport(documentXML:numberingXML:withCells:)` 回傳 `ClassificationReport`：分類結果，加上讀不到 `w14:paraId` 的段落數。
  - `FormResult.fieldSizeEvidence`（`FieldSizeEvidence`）：推定字級時的填寫段落數、有明確字級的段落數、從樣式繼承字級與讀不出字級的段落數，以及實際採用的樣本數。
  - `FormPlan.previewTableDefaults(in:)` 列出 `apply` 會選取或略過的儲存格（`TableCellPreview`：座標、原因、段落 ID、前 30 字），不改檔案。
- **`word/settings.xml` 的 `<w:documentProtection>` 有了型別模型，可以讀取、設定、移除**（#113）：以前這個元素只留在原樣保存的設定樹裡，呼叫端看不到文件有沒有限制編輯，也沒有 API 能加上或拿掉限制。新增 `WordDocument.documentProtection: DocumentProtection?`（`nil` 表示沒有這個元素）與值型別 `DocumentProtection`，欄位是 `edit`（`none`／`readOnly`／`comments`／`trackedChanges`／`forms`，不認得的值以 `.unknown(原字串)` 保留）、`formatting`、`enforcement`；其餘屬性（密碼雜湊用的 `w:hashValue`、`w:saltValue`、`w:spinCount`、`w:algorithmName`，以及舊式的 `w:hash`、`w:salt`、`w:crypt*`）依原順序放在唯讀的 `preservedAttributes`，寫回時原樣輸出。
  - 讀：依元素的 local name 比對，Strict 命名空間的設定檔一樣讀得到；開關值 `1`／`true`／`on` 與 `0`／`false`／`off` 都認得。屬性不存在時 `edit` 是 `.none`，`formatting` 與 `enforcement` 是 false。讀取不會把 `settings.xml` 標成已修改。
  - 寫：值沒有變就不動這個元素。沒有動到設定的存檔，`settings.xml` 逐位元組不變；因為其他設定（追蹤修訂、`evenAndOddHeaders`）而重寫時，元素的屬性、順序與值照舊。值有變時只改有變的屬性，密碼雜湊留著。原本沒有元素時，插在 `CT_Settings` 規定的位置（`doNotTrackFormatting` 之後、`autoFormatOverride` 之前）。設為 `nil` 時移除元素。
  - 不計算也不驗證密碼雜湊：`DocumentProtection(edit:formatting:enforcement:)` 建出來的保護沒有密碼。把這樣的值指定給有密碼的文件，會換掉整個元素，雜湊也一併拿掉。`hasPasswordHash` 可以查元素是否帶有雜湊。
- **`Paragraph.textRevisionLength`**（PsychQuant/che-word-mcp#276）：文字修訂產生器可定址的文字長度——段落自己的
  run 在「全部接受」檢視下的文字，行內方程式算可見文字；超連結、欄位、content control 的文字不在內。
- **`Revision.isParagraphMark`**（#231）— 修訂只在段落標記上、沒有文字時是 `true`。Word 給插入段落的標記與文字各一個 id，清單裡因此有兩筆，這是沒有文字的那一筆。
- **`WordDocument.revisionMarkupCounts()`**（PsychQuant/che-word-mcp#323）— 依元素名稱回報存檔後還有幾個修訂標記，包含 `getRevisionsFull()` 不列的段落標記、表格列與儲存格。全部接受前後各呼叫一次，就知道處理了幾個、剩下什麼。

### Changed

- **測試讀過的文件都會清掉解壓目錄**（#187）— 直接呼叫 `DocxReader.read` 而沒有關閉文件的測試改用 `readAutoClosing`，跑完測試不再在暫存目錄留下解壓目錄。只改測試。
- **忽略數學上下標的文字比對變快**（#207）— `AnchorLookupOptions.canonicalizeMathScriptVariants` 先看有沒有需要轉換的字元，沒有就直接回傳原文；有的話只處理那幾個字元，不再把整段正規化。轉換結果不變。1200 段中英文、Linux、最佳化編譯：純比對的時間從關閉選項時的約 4.5 至 10 倍降到約 1.4 至 2 倍。
- **行內公式的插入**（#21、#22、#23）
  - **行為改變**：`insertEquation(at: InsertLocation, …, displayMode: false)` 收到段落索引以外的定位時，改丟 `InsertLocationError.inlineModeRequiresParagraphIndexForAnchor(_:)`，帶著定位的種類（例如 `afterText`）。舊的 `inlineModeRequiresParagraphIndex` 保留但不再丟出。這是新的 case，對這個 enum 寫窮舉 `switch` 的呼叫端要補上。
  - 找段落與插入合併成一次走訪，不再經過已棄用的 `Int?` 版本。剛插入的行內公式不必存檔再讀，文字定位就找得到，和獨立公式一樣。
  - 已棄用的 `Int?` 版本不能丟錯誤；它的棄用訊息現在寫明：行內模式下，索引超出範圍或段落在內容控制項裡時什麼都不做。
- **套件自己不再用已棄用的 `Paragraph.commentIds`**（#18）— 儲存的位置改為內部屬性，`commentIds` 成為讀寫它的計算屬性。公開 API、寫出的內容與 `==` 都不變，只是編譯這個套件時不再出現它的棄用警告。
- **DocxForm：自動推得的字級把繼承字級的欄位也算進去**（PsychQuant/macdoc#374）— 以前只算自己寫了 `w:sz` 的 run，所以十欄裡只有一欄寫了 14 pt 時，十欄都變成 14 pt。
  - `FormPlan.apply` 有給 `stylesXML` 時，沒寫字級的 run 依字元樣式、段落樣式、表格樣式、文件預設的順序取得實際字級；都沒有時是 10 pt。表格樣式只看整張表的字級，不看個別列或欄的條件格式。
  - 沒給或讀不出樣式時照舊只算有寫的，`FormResult.fieldSizeEvidence` 的 `fieldsWithUnknownSize` 說明有幾欄沒算到。
  - **行為改變**：推得的字級可能和以前不同；所有欄位都沒寫字級、但有樣式可查時，不再以 `FormError.noFieldSize` 拒絕。
- **一次套用多個操作時，時間和段落數成正比**（#288）— 以前每個操作都複製整棵樹，再從頭找一次目標段落，所以 2,000 個帶格式段落的重播要 24 秒（debug build，Linux），現在是 0.08 秒。`word reverse`、腳本執行與 `WordDocument.apply(operations:)` 都受益，輸出不變。`setText`、`setParagraphStyle` 等其他操作仍會各找一次目標。
- **slot 的值含換行或 tab 時報錯**（PsychQuant/macdoc#325）。以前原樣寫進 `<w:t>`，Word 顯示成一個空白，沒有任何警告。XML 1.0 不允許的字元（例如從 Word 複製手動換行得到的 U+000B）以前只有 `// @slot-raw` 會拒絕，另外兩種會寫出壞掉的檔案；現在三種 slot 形式都檢查，錯誤帶 slot 名稱；要多段文字請用多個 slot。
  - 值和範本原文相同時不檢查，所以原文本來就含這些字元的文件，預設值照樣重播。為此，這種段落的 slot 改用 `// @slot` 指示行，不再寫成段落內文的參數。
  - **行為改變**：舊版匯出的腳本，如果參數寫在段落內文、預設值又含換行或 tab，匯入會報錯，要重新匯出。
- **`scriptPipelineExecute` 拒絕不認得的 `op_type`**（PsychQuant/macdoc#324）— 以前略過，文件少了那項內容卻照樣寫出。新的錯誤是 `ScriptPipelineError.unknownOperations`，列出全部 `op_type`，不寫出檔案。`ScriptImporter.parse` 與匯出不變，未知操作仍原樣保留。
  - `ScriptPipelineError` 這一版多了五個 case：`unknownOperations`、`unknownSlotNames`、`wrongSlotValueType`、`templateChanged`、`outputIsTemplate`。對它寫窮舉 `switch` 的呼叫端要補上。
- **DocxForm：拒絕重複的 entry 名稱、含控制字元的名稱，以及會被當成 `..` 的段**（PsychQuant/macdoc#266）— `DocxPackage.read`、`readParts` 與 `rewriteDocument` 遇到下列名稱時拒絕整個封裝，不論命令會不會讀到那個 entry：
  - 兩個 entry 同名（逐位元組比對，ASCII 大小寫視為相同），新的錯誤是 `DocxPackageError.duplicateEntryName`（對 `DocxPackageError` 寫窮舉 `switch` 的呼叫端要補上）。以前讀第一個，改寫時卻把每一個都換成同一份內容，第二份無聲消失。
  - 名稱含控制字元（Unicode 類別 Cc，包括 NUL），或有一段只由點與空白組成而且至少兩個點（`.. `、`...`、`. .`）。這兩類沿用 `suspiciousEntryName`。
  - 兩種錯誤訊息裡的控制字元與看不見的字元都寫成 `\u{…}`。資料夾 entry 照舊原樣保留。
- **DocxForm：欄位多、刪除多時不再重複讀整份 part**（PsychQuant/macdoc#265）— 不同儲存格的欄位合併成一次編輯；刪除檢查只在每次判定時讀一次範圍標記，不再對每個被刪的段落各讀一次；掃描先數 `<` 的個數再配置標籤陣列。輸出與以前逐位元組相同。點名刪除的段落不再兩兩比對，8,000 段由 26 秒降到 0.4 秒（debug build，Linux）。
- **DocxForm：`rewriteDocument` 可指定讀取上限與暫存目錄前綴**（#240 的其中兩項）— `DocxPackage.rewriteDocument` 新增三個有預設值的參數：`limit` 與 `maxEntries` 原樣傳給 `read`（與 `read`／`readParts` 相同，預設仍是 512 MB 與 10,000 個 entry），路徑由模型提供的呼叫端可以收更低的上限；`stagingPrefix` 決定輸出檔旁那個私有暫存目錄的名稱前綴。預設前綴由 `.macdoc-form-` 改為 `.docx-form-`（`DocxPackage.defaultStagingPrefix`），不再帶單一呼叫端的名字。前綴為空、超過 64 個位元組、或含 `/`、`\`、控制字元（U+0000 到 U+001F、U+007F 到 U+009F，含 NUL）時，在讀寫任何東西之前就以 `writeFailed` 拒絕；其他檔案系統不接受的前綴（例如 APFS 不收未指派的字碼）要到建立暫存目錄時才會失敗，不留下任何輸出，訊息會指出是哪個前綴。`DocxPackageError.tooLarge` 的訊息改為寫出實際套用的上限：不是整數 MB 時改用 KB 或位元組（以前 2999 個位元組的上限會寫成 0 MB，1.5 MB 會寫成 1 MB），整數 MB 的訊息不變；`read` 與 `readParts` 的訊息相同。既有呼叫不需要改。訊息裡的 CLI 旗標名稱（#240 第一項）這次沒有動，要與 macdoc 的 CLI 測試一起調整。
- **內部重構：走訪 `BodyChild` 的共用機制 `BodyChildVisitor`／`BodyChildWalker`，`DocumentWalker.walkAllParagraphs` 先改用它**（#28 的第一步）。各個手寫的 walker 各自決定要不要進表格儲存格、巢狀表格與 content control；現在由 visitor 的三個屬性寫明，預設都進入。沒有公開 API，走訪的順序與範圍都和以前相同。
  - 分成唯讀與可修改兩個版本，耗時都與表格列數成正比。`Table.rows`、`TableRow.cells`、`TableCell.paragraphs` 是計算屬性，以 `table.rows[r].cells[c].paragraphs[p]` 逐段傳成 `inout` 時，每一段都會複製整個 `rows` 陣列，耗時隨列數平方成長。每次讀檔的書籤 id 校正都會走訪全文，所以兩個版本都不用這種寫法，並各有一個列數 1000 對 4000 的比例測試。
  - 可修改的版本寫回儲存格時不改變段落與巢狀表格的數量，所以儲存格的區塊順序紀錄（#248）仍然有效。
  - 其餘 walker 還沒有改用：取代文字、文字搜尋、修訂傳遞、欄位更新各需要能擲出錯誤的 visit、提早結束、列欄位置或是否在 body 頂層的資訊，目前的 protocol 沒有提供。
- **`Endnote` 與 `EndnotesCollection` 搬到自己的檔案**（#46）：`Models/Footnote.swift` 原本同時放了註腳與章節附註兩組型別，現在拆成 `Footnote.swift`（`Footnote`、`FootnotesCollection`、`FootnoteError`）與 `Endnote.swift`（`Endnote`、`EndnotesCollection`、`EndnoteError`）。純搬移，宣告內容與行為都沒有改變。
- **`updateAllFields(isolatePerContainer:)` 的語意寫成文件，並整理標題計數的宣告位置**（#47、#49、#50）：新增 `references/updateAllFields-isolation.md`，說明兩種模式下計數器的範圍、回傳值、標題重設在容器裡的行為，以及哪些 part 會被標成已修改；函式的 doc comment 連到這份文件，並新增 `UpdateAllFieldsIsolationSemanticsTests` 逐列對應。程式行為沒有改變：註腳與章節附註的標題計數基準改為整組宣告一次（和它們的計數器一致），並在四個容器迴圈與走訪函式上註明這個 `inout` 參數在容器端不會被寫入。
- **全部接受／全部拒絕的時間和修訂數成正比**（#233）— 每個 part 只走一次；以前每筆修訂都走好幾次。debug build 上，2400 段、每段一筆插入約 0.4 秒。

### Fixed

- **WordprocessingML 用 `w` 以外的前綴（或預設命名空間）的文件，讀到的內容與用 `w` 時相同**（#19）— 以前段落屬性、大部分字元格式、表格屬性與圖片都讀不到，改寫的段落因此遺失格式。沒有改到的區塊沿用來源的 bytes 與前綴，改寫的區塊用 `w`。把 `w` 綁到其他命名空間的文件，以及 Strict 格式用其他前綴的文件，維持原狀。
  - 段落之間有書籤標記的文件也一樣；接受全部修訂時，`tblGridChange` 這類 typed model 沒有讀的紀錄也會拿掉。
  - 操作改過內容控制項裡的段落之後再做 typed 修改，控制項裡的文字與格式也會保留；以前整個控制項的內容從存檔消失。
- **改寫表格時，儲存格、列與表格裡沒有 typed 表示的內容留在原位**（#45）— 段落之間的內容控制項與書籤標記，以及包住整列或整格的內容控制項，以前在改任何一格時連同裡面的文字一起消失。現在原樣寫回。
  - 加減列、儲存格、段落或巢狀表格時，它們跟著前後的內容移動。全部接受／拒絕修訂、刪除註解、註腳、尾註與圖片時，也會處理到它們裡面。
  - **行為改變**：對只有內容控制項的儲存格呼叫 `updateCell`，新文字成為控制項後面的一段，以前會取代整個控制項。
  - 第一列有內容控制項包住的儲存格，或有跨欄的儲存格時，`w:tblGrid` 保留來源的欄寬；以前一律由第一列 typed 儲存格的寬度重建，欄數因此變少。第一列改過之後仍由它的儲存格決定。
  - 儲存格最後只剩以表格結尾的內容控制項時，補上規格要求的空段落。
  - 它們在 typed model 裡仍然看不到：`cells`、`paragraphs` 與 `nestedTables` 不包含它們，文字搜尋與取代也找不到裡面的文字。
- **套用操作之後，typed body 和 reader 讀同一份 XML 的結果相同**（#106）— `setParagraphText`、`apply(operations:)`、`apply(log:)` 與 `resyncBodyFromDocumentTree()` 重建 `body.children` 時：
  - 內容控制項與沒有 typed 表示的 body 子元素（範圍標記、廠商擴充）留在原位，以前從 `body.children` 消失，後面的索引因此位移。`body.tables` 也包含內容控制項裡的表格。
  - 操作沒有動到的段落與表格保留讀到的完整內容（格式、圖、定位字元），以前只剩文字。所以之後再做 typed 修改並存檔，不會把其他段落寫成純文字；沒動到的區塊沿用來源的 bytes，操作改過的區塊由它的節點寫出。
  - 操作改過或新增的段落與表格，typed 檢視仍只有文字。
- **改寫一個段落或表格時，原樣保留的 XML 不再遺失空白與文字方塊**（#249 的形態 1、2a、4）— 改表格的一格會重寫整張表格，其他儲存格裡的這些內容以前因此遺失：
  - 帶 `xml:space="preserve"`、只有空白的文字，在文字方塊、混有非 run 子元素的修訂、內容控制項、公式裡存檔後變成空字串。Foundation 剖析時會丟掉它們；現在剖析後先放回去，再取原樣的 XML。
  - 文字方塊裡有公式時，整個 run 會被換成那個公式。現在 run 完整保留。**行為改變**：這種 run 的 `rawXML` 不再是公式，`semantic` 也不再是 `ommlFormula`；公式直接在 run 底下時照舊。
  - 沒有 `xml:space="preserve"` 的純空白 `<w:t>`（形態 5）不變。
- **非 ASCII 的命名空間前綴可以宣告在 part 的根元素上**（#126）— `<w:document xmlns:é.math="…">` 以前以 `XMLHardeningError.invalidAttributeName` 拒絕，因為根元素的屬性名稱另有一道只收 ASCII 的檢查。現在它和 `XmlTreeReader` 用同一條 XML 1.0 `Name` 規則；不合法的名稱照樣拒絕。
- **宣告超出 `Int64` 的大小時拒絕解壓，不再當掉**（PR #154 剩下的部分，#130）— ZIP64 記錄把壓縮後大小寫成 `UInt64` 上限的小檔案，在預設上限下會讓程序中止；壓縮前大小同樣偽造時，呼叫端把上限設為 `.max` 也會。現在兩者都在解壓前以 `WordError.invalidDocx` 拒絕。
- **刪除圖片、註解、腳註、尾註時，正文裡的引用一起移除**（#245）— `deleteImage`、`deleteComment`、`deleteFootnote`、`deleteEndnote` 以前只刪資源，讀進來的引用留在正文，存檔後指向不存在的關係、註解或註腳；編號重用時還會接到新的內容上。現在段落、表格（含巢狀）、內容控制項、超連結、欄位、修訂，以及以原始 XML 保存的內容都會處理，註解的範圍標記也一樣。沒有引用的區塊沿用原 bytes。
  - 只有引用的 run 整個移除；同一個 run 裡的文字保留。**行為改變**：`deleteImage` 以前把圖所在的 run 連同文字一起刪掉。
  - **行為改變**：圖片是群組、文字方塊或物件的一部分時，`deleteImage` 拒絕，文件不變：單獨拿掉它會連帶刪掉其他內容。
- **再加一個預設頁首或頁尾時，新的會生效**（`addHeader`、`addHeaderWithPageNumber`、`addFooter`、`addFooterWithPageNumber`）— 讀進來的文件已經有預設頁首時，新的 part 會寫出，參照卻還是舊的。
- **在尾端加內容之後再編輯，沒被碰的區塊仍沿用原 bytes**（#241）— 以前只要 append、op-log 編輯或套用格式設定檔動過 live tree，之後的 typed 編輯就整份重寫，沒被碰的區塊失去 typed model 沒有的內容。現在區塊的原 bytes 在讀檔時就記下，不看 live tree 後來怎麼變。
- **tree-backed 讀法（`wireTreeBackedViews: true`）的修改會寫進存檔，也不再遺失格式與圖**（#244、#250）
  - reader 接上樹節點的段落與表格，只要節點沒被直接改過，`runs` 與 `rows` 回傳讀到的完整內容，不再是只有文字的 stub。經由它們的修改（`updateParagraph`、`updateCell`、`updateCellParagraph`…）會生效，被改寫的段落保留其他 run 的格式、tab 與圖。
  - **行為改變**：這樣改過的段落與表格不再連著樹節點，`xmlNode` 與 `id` 變成 `nil`。從這種表格取得的列與儲存格也沒有 `xmlNode`。
  - 節點已被直接改過的段落，`runs` 的修改寫進樹；這種表格的 `updateCell` 改為拒絕，以前安靜地什麼都不做。
  - 樹被直接改過之後的存檔，只重寫改過的區塊，而且由節點寫出，其他內容不變。
- **儲存格加減段落或巢狀表格之後，其他內容維持來源順序**（#252）— `A, 表格, B` 加一段，存成 `A, 表格, B, 新段`，以前是 `A, B, 新段, 表格, 空段`。加在中間的放在它後面那個同類 block 之前，移除的只拿掉自己的位置，所以移除再放回去會得到原來的儲存格。
- **包住整列或整格的內容控制項不再讓後面的保留空白錯位**（#249 的一部分）— 被略過的列與格裡的 `<w:t>` 現在計入空白 overlay 的序號。
- **第一次新增註解、註腳、尾註、清單定義或設定時，存檔會登記這個 part**（#203、PsychQuant/che-word-mcp#301）— 從檔案讀入的文件以前只在新增頁首、頁尾、圖片、超連結，或呼叫端自己標記時，才重寫 `[Content_Types].xml` 與 `word/_rels/document.xml.rels`。所以第一個註解會寫出 `word/comments.xml`，卻沒有 Override 與 relationship，Word 顯示空白的註解。現在比對的是這次實際寫出的 part。
  - 來源沒有 `docProps/core.xml` 或 `docProps/app.xml` 時，第一次寫出它們的存檔也在 `_rels/.rels` 加上關係。以前檔案寫了，標題與作者等屬性卻讀不到。
  - 重寫這兩個檔時不再當成刪除：只有分隔線的註腳與尾註、沒有回覆或已解決註解的 `commentsExtended.xml`、以絕對路徑指到的頁首頁尾、外部連結的圖片。它們以前會失去登記，檔案卻還在。
  - 來源沒有的 `fontTable.xml`、`settings.xml`、`docProps/*` 不再被登記成不存在的 part；範本與含巨集文件的主 part 保留原本的 content type；圖片的 `Target` 與註解、註腳、尾註的 relationship id 保留來源的寫法；用單引號寫的 `[Content_Types].xml` 不再遺失原有的宣告。
  - 刪掉最後一個註解、註腳或尾註後存檔，舊內容不再留在檔案裡。
  - 把最後一個已解決的註解改回未解決，或刪掉最後一個有回覆或已解決的註解後存檔，`commentsExtended.xml` 也跟著更新。以前舊檔原樣留下，重新開啟又是已解決。
  - **行為改變**：來源的 rels 不合規時（例如同一個 id 宣告兩次），或寫法是合併程式讀不了的（屬性用單引號、含 XML 註解）時，第一次新增上述 part 的存檔會以具名錯誤拒絕。以前存得出去，但新的 part 沒有登記。
  - **行為改變**：來源的註解、註腳或尾註放在別的檔名（例如 `word/comments2.xml`）時，新增這一類內容的存檔以 `WordError.invalidDocx` 拒絕。本函式庫只讀固定的檔名，照寫會讓原有的內容整批從文件消失。其他編輯照常存檔。
- **同一種 relationship 宣告兩次時，第二個不再無聲消失**（#201）— settings、numbering、註解、註腳、尾註的第二個關係原樣保留。styles 與 fontTable 指到兩個不同的 part 時，以既有的 `DocumentFormattingProfileError.duplicateRelationship` 拒絕寫出（PsychQuant/macdoc#196 的規則），以前第二個先被丟掉，這個檢查看不到。
- **執行腳本時，檔案系統的錯誤改用 `ScriptPipelineError`**（#108）— 輸出資料夾不存在、沒有寫入權限、檔名太長、寫出失敗，以及腳本、範本或比對用的檔案讀不出來，以前丟出 Foundation 的原始錯誤，還指著呼叫端沒聽過的暫存檔。現在新增五個 case：`outputDirectoryMissing`、`outputDirectoryNotWritable`、`outputNameTooLong`、`outputWriteFailed`、`inputUnreadable`，訊息只寫呼叫端給的路徑。對 `ScriptPipelineError` 寫窮舉 `switch` 的呼叫端要補上。
  - 暫存檔名不再包含輸出檔名，所以檔案系統接受的檔名都能用，以前要再短 52 個字元。
- **改一項版面設定時，`<w:sectPr>` 的其他設定原樣保留**（#307）— 以前 `addHeader`、改邊界或欄數會把整段 `sectPr` 依 typed 欄位重寫，直排（`textDirection`）、紙匣（`paperSrc`）、註腳與尾註編號（`footnotePr`、`endnotePr`）、`bidi`、`rtlGutter` 等模型沒有欄位的設定，以及 `pgSz` 的 `w:code` 這類屬性，都無聲消失。現在只重寫改過的那一項，其餘沿用來源的原文，來源在 `sectPr` 或外層宣告的命名空間也一起保留。
  - `pageNumberStartValue` 單獨設定時也寫出 `<w:pgNumType w:start="…"/>`，以前要同時有 `pageNumberFormat`。
  - **行為改變**：來源沒有 `<w:cols>`、`<w:docGrid>`、`<w:pgSz>` 或 `<w:pgMar>`，而且沒有改過時，不再補上預設值。
  - **行為改變**：`<w:titlePg w:val="0"/>` 讀成關閉，以前讀成開啟。`<w:lnNumType>` 沒有 `w:restart` 時讀成 `.newPage`（schema 的預設），以前讀成 `.continuous`，重寫後行號就不再每頁重新起算。
  - 兩個 `SectionProperties` 只差在模型沒有欄位的子元素時，現在不相等。
  - 限制：改到的那一項整個元素重寫，它本身沒有欄位的屬性（例如 `lnNumType` 的 `w:distance`、`pgNumType` 的 `w:chapStyle`）不保留。
- **`<w:sectPr>` 的子元素依 schema 順序寫出**（#200）— 行號、頁碼、欄的順序以前是 `pgNumType`、`cols`、`lnNumType`，現在是 `lnNumType`、`pgNumType`、`cols`。以前寫出的檔案，下次重寫這段 `sectPr` 時也會改正。
- **編輯帶分節符的段落時，分節符與那一節的版面設定不再消失**（#228）— reader 以前略過段落層的 `<w:pPr><w:sectPr>`，那一段一經 typed 輸出，該節就併入下一節，紙張方向、邊界、頁首頁尾參照與欄數都遺失。整份重寫時（#241 的情況）也一樣保留。
  - **行為改變**：`ParagraphProperties.sectionBreak` 讀檔時會有值，以前一律是 nil；來源沒有 `<w:type>` 時是 `.nextPage`。改成別的類型時只改類型，設成 nil 時整個分節符連同版面設定一起移除。
  - **行為改變**：讀進來的段落值被複製、插入到別處時，分節符跟著複製，和其他屬性一樣。只想沿用格式時，先把 `sectionBreak` 設成 nil。
  - `applyParagraphPropertiesAsRevision` 的新屬性沒有分節符時，保留原有的：`<w:pPrChange>` 無法記錄分節符被移除。
- **重寫 `<w:document>` 開始標籤時，屬性維持來源的順序**（#87）— 以前一律排成 `xmlns:w`、`xmlns:r`、其餘依字母序。來源沒有的屬性接在後面，順序照舊。
- **欄位指令被拆成多個 run 時整段讀出**（#26）— 改過欄位代碼後，Word 常把一個指令拆到好幾個 `w:instrText`。`FieldParser` 以前只留最後一段，這種 SEQ 認不出來，`updateAllFields` 也就不計數。**行為改變**：現在接成完整的指令。
- **把公式放到段落最後時，也在 `insertFootnote`、`insertEndnote` 加的註標後面**（#205）— **行為改變**：`spliceOMath(…, position: .atEnd)` 以前把公式寫在這些註標前面。註標只在有東西要放到它後面時才記下位置，其餘情況照舊寫在最後，讀入再存檔的內容不變。`inlineFragments` 的順序相同。
- **`updateAllFields` 也更新超連結、`w:fldSimple`、`mc:AlternateContent` 與行內內容控制項裡的 SEQ**（#26）— **行為改變**：這些容器裡的 SEQ 以前不計數也不改寫，現在依文件順序一起編號，所以同一份文件後面的編號可能比以前大。`mc:AlternateContent` 只算一次；兩個分支的欄位相同時都寫入同一個號碼。`w:fldSimple` 沒有結果文字時補上一個 run，有 `\h` 的除外。超連結裡不是 run 的內容留在原位。還沒有涵蓋：超連結或內容控制項裡面的 `w:fldSimple`。
- **隱藏的編號不再擋住同一處的其他編號**（#26）— `mc:AlternateContent` 裡有 `\h` 的 SEQ 時，旁邊的 SEQ 以前計了數卻沒有寫入。內容控制項裡有很多 SEQ 時也變快。
- **`updateAllFields` 依欄位的編號格式寫入號碼**（#26）— **行為改變**：`\* ROMAN`、`\* roman`、`\* ALPHABETIC`、`\* alphabetic` 的 SEQ 以前一律寫成阿拉伯數字，例如 `III` 變成 `3`。
- **`updateAllFields` 換掉整個結果**（#26）— 一個 SEQ 的結果被拆成多個 run 時，以前只換掉第一個，後面的舊數字留著，例如 `1`、`0` 更新成 1 會變成 `10`。段落直屬的 run 與超連結都一樣。
- **取代文字後，同一段有 `mc:AlternateContent` 的文件存得了檔** — 段落裡有 `mc:AlternateContent` 時，就算它的 fallback 沒有比對到任何文字，`replaceText` 也會把它記成改過，存檔時丟出 `RoundtripError.unserializedFallbackEdit`。現在只有真的改到 fallback 才會。
- **跨 run 的文字取代保留後面 run 的格式**（#193）— **行為改變**：比對到的文字跨越多個 run、而取代文字的字數相同時，取代文字依原本的 run 邊界切開，每個字沿用原位置那個字的格式；以前全部併進第一個 run，後面 run 的字型等格式會遺失。字數不同時仍整段沿用比對起點那個 run 的格式，規則寫在 `TextReplacementEngine` 的說明裡。正規表示式以展開後的文字計算字數。超連結、`w:fldSimple`、頁首頁尾、註腳與行內內容控制項都適用。行內內容控制項裡被改動的 `w:t` 若開頭或結尾是空白，會補上 `xml:space="preserve"`，否則 Word 會丟掉那個空白。
- **run 以組合字元開頭時，文字取代改到正確的位置**（#193）— Word 可能把一個字和它的附加符號（例如聲調、泰文母音）拆到兩個 run。以前同一段後面的比對都會往前偏一個字，改掉不相干的文字。正規表示式的比對若只含一個字的一部分，那個字不改，現在也不再算進取代次數。
- **幾個邊界情形**（#298 的其中幾項）
  - 操作紀錄：不認得的操作，payload 裡有 `op_id`、`ts`、`source`、`op_type` 這些鍵，或 payload 不是物件時，也能寫出再讀回，寫在 `"$payload"` 底下。其他 payload 的位元組不變。`opType` 含控制字元時，匯出的腳本讀得回來。
  - slot 取代標籤之後的文字時，`mc:AlternateContent` 裡的書籤與註解標記只留一份，以前 `mc:Choice` 與 `mc:Fallback` 各留一份。
  - 改掉或刪除內容控制項之後，`body.tables` 不再列出已經不在的表格。
  - **行為改變**：`m:nary` 的運算子不在 `MathNary.NaryOperator` 裡時（例如 `∭`，或 `∫` 加 U+FE00），讀成 `UnknownMath` 並原樣寫回，以前一律變成 `∑`。用字元參照寫的運算子現在認得。
  - **行為改變**：`replaceContentControlContent` 收到以文件宣告過的前綴開頭、但不合語法的片段（例如 `<m:oMath><m:r></m:oMath>`）時擲出 `WordError.parseError`，以前把標記當文字寫進文件。`<mailto:a@b.com>` 這類文字照常接受。
  - **行為改變**：DocxForm 把 `./word/document.xml`、`word//document.xml`、`word\document.xml` 與 `word/document.xml` 當成重複的 entry，一起出現時拒絕。
- **DocxForm：格線讀得出、但段落不在任何儲存格裡時，不再說整張表讀不出**（#255）— `CellPosition` 新增 `.notOnGrid(table:)`，寫成 `t2:-`；`.unreadableTable(table:)`（`t2:?`）只用在格線讀不出的表格。
  - **行為改變**：段落屬於哪張表，`classify` 現在與 `TableDefaults` 用同一套規則。直接放在 `w:tbl` 底下的段落以前沒有位置，現在是 `.notOnGrid`。Word 不會產生這種結構。
  - `CellPosition` 多了一個 case；對它寫窮舉 `switch` 的呼叫端要補上。
- **DocxForm：屬性值沒有加引號的文件會被拒絕**（#253）— **行為改變**：以前這種屬性之後的屬性都讀不到，帶 `w14:paraId` 的段落因此不列出也不計入。XML 規定屬性值一定要加引號，所以 `XMLTagIndex` 現在以 `XMLScanError.malformedAttribute(at:)` 拒絕，和其他格式錯誤一致。
  - `XMLScanError` 多了一個 case；對它寫窮舉 `switch` 的呼叫端要補上。
- **raw channel 的 slot 不再把註解、處理指令與 CDATA 裡的內容當成標籤**（#258、#257）— 找段落與讀段落內容現在共用同一個由前往後的掃描。以前註解裡的 `<w:t>` 會被讀成文字，註解裡的 run 會決定新文字的格式，`w:pPr`、`w:rPr` 前面有註解時格式會遺失。
  - `<w:t>` 裡的註解與處理指令不算文字，CDATA 的內容算，而且照原樣讀。
  - 掃描不再以 `Character` 為單位。以前 `w:t` 的文字以組合字元（例如 U+0E34）開頭時，填值會連同後面的段落一起無聲刪掉。
  - 段落標記的 `w:rPr` 裡什麼都沒有時，不論標籤怎麼寫，填入的 run 都不帶空的 `w:rPr`。
  - 讀檔還原只有空白的文字時，也認得 `>` 前有空白的結束標籤（`</w:t >`）。
  - **行為改變**：帶這類標記的文件，以前的版本匯出的腳本要重新匯出，因為預設值裡的文字會不同。
- **段落裡的內容控制項不再寫成 `w:p` 包 `w:p`**（#301）— 純文字與 `updateContentControl` 的新文字現在寫成 run；`replaceContentControlContent` 給段落 XML 時取出其中的 run，段落之間換行，段落格式不保留。body 層的控制項收到只有 run 的片段時，補上一個段落。以 `<m:oMath>`、`<mc:AlternateContent>` 開頭的內容原樣寫出，以前被當成純文字跳脫。`ContentControl.toXML()` 仍輸出 body 層的形式；它的純文字現在帶 `xml:space="preserve"`。`replaceContentControlContent` 收到只有註解的 XML 時，註解不會變成看得見的文字。段落在 `w:customXml` 或 `mc:AlternateContent` 裡時也一樣取出。
- **行內控制項裡巢狀的控制項留在原位**（#302）— 改同一段的文字再存檔時，原本在文字前面的巢狀控制項以前會跑到文字後面。刪掉其中一個巢狀控制項時，其餘的也留在原位。
- **`updateContentControl` 與 `replaceContentControlContent` 換掉整個內容**（#303）— 行內控制項裡巢狀的控制項以前會留在新內容後面，現在照說明一併移除，和 body 層的控制項一致。
- **讀公式時，數學重音與以組合字元開頭的文字不再變成空字串**（#299）— `<m:chr m:val="U+0302"/>` 這類重音以前讀成空的，再輸出就不見了。`<m:t>` 帶 `xml:space="preserve"` 時文字以前也讀成空的；同一個 run 有多個 `<m:t>` 時會夾帶標籤。`MathRun` 頭尾有空白時寫出 `xml:space="preserve"`。`NestedField` 的欄位指令與結果文字會跳脫。沒有寫 `m:chr` 的重音讀成帽號（U+0302），沒有寫的 `m:nary` 讀成積分（以前是總和），兩者都不再取用底式裡另一個公式的字元；`&#x302;`、`&quot;` 這類參照也會解開。
- **`updateContentControl` 與 `replaceContentControlContent` 對 body 層的內容控制項有作用**（#300）— 以前呼叫成功，存檔後仍是舊文字。`replaceContentControlContent` 給的 XML 原樣寫入，重新開檔後才會出現在 typed 的段落裡。
- **`<`、`&` 後面緊接組合字元或 ZWJ 時，寫出的 XML 不再不合法，合法的檔案也讀得進來**（#296）— 跳脫與解參照以前以 `Character` 比對，`<` 加組合字元是另一個 `Character`，所以沒有跳脫，整份文件打不開；讀入 `&lt;` 後面接組合字元的檔案則報 `invalidEntityReference`。現在都逐 Unicode scalar 進行。tree 寫出屬性值裡的 CR LF 時也會跳脫，讀回不再變成空白。
- **同一個 paraId 在多個 part 時，操作固定改同一份**（#297）— `word/document.xml` 優先，其餘依路徑排序；以前每次執行可能不同。
- **tree 模式的段落與表格對到自己的節點**（#242 的這一部分）— body 層有書籤、範圍標記或內容控制項時，`wireTreeBackedViews: true` 以前會重複一段、漏一段，`ReverseExtractor.paragraphsOnly` 也因此讀錯。
- **填 `// @slot-raw` 時認得標籤裡外的空白與換行**（#163）— `w:pPr` 前面是 CRLF 時以前會丟掉段落格式；`<w:r`、`<w:t` 後面接換行或 tab 時，以前讀不到文字與格式；結束標籤的 `>` 前有空白時（`</w:pPr >`），以前會丟掉段落與文字格式，或把標籤讀成文字。
  - **行為改變**：這類文件以 3.22.0 以前的版本匯出的腳本要重新匯出。舊腳本裡的預設值少了當時讀不到的文字，現在會被當成新的值，段落因此改成那個不完整的文字，而且不報錯。
- **slot 的幾個邊界情形**：清單第一項與原文相同、後面還有項目時，也檢查跨段落的欄位（#295）；標籤後有 XML 註解時，後面的書籤與註解標記不再遺失；標籤尾端有空格而 `<w:t>` 帶 `xml:space="default"` 時，空格保留（PsychQuant/macdoc#326）。
- **換行是 CRLF 的 JSONL 檔可以有空白行**，和 LF 的檔一樣略過；`XmlTreeWriterError` 的 `localizedDescription` 寫出原因；讀不懂的公式的 `visibleText` 不再把 `&amp;lt;` 解兩次。
- **`paragraphsOnly` 不再無聲漏掉文字**（#284）— 段落文字以前只取直屬 run 的 `<w:t>`，定位字元、換行，以及超連結、行內內容控制項、追蹤插入裡的文字都不見，回傳值也沒有提到。
  - 現在依文件順序帶出接受全部修訂後看得到的文字。定位字元與換行在腳本裡是 `Tab()` 與 `Break()`；被刪除的文字與欄位代碼不帶。段落標記被追蹤刪除時，該段接到下一段。只有文字的段落，輸出不變。
  - 圖片、公式、符號、註腳與註解標記仍不帶進腳本，但會列在 `omittedBlocks`：新的 `OmittedBodyBlockReason.inlineContent(name:)`，每段每種元素一筆，`index` 是該段落的位置。分頁與分欄在腳本裡成為換行，以 `br` 回報。格式不帶，也不回報。
  - `OmittedBodyBlockReason` 多了一個 case；對它寫窮舉 `switch` 的呼叫端要補上。
  - 有 `Tab()` 或 `Break()` 的段落不能指定 slot，會以 `slotDesignationFailure` 拒絕。
  - `<w:ruby>` 帶出本文，注音以 `ruby` 回報；表單核取方塊以 `checkBox` 回報。
  - 段落的 `w14:paraId` 和前面的重複時，腳本裡改用 `p<N>`（已被用掉就加 `-2`、`-3`…），否則兩段的操作會落在同一段。
- **腳本裡夾在文字中間的 `Tab()`、`Break()`、`NoBreakHyphen()` 留在原位**（#284）— `ScriptImporter` 以前把段落的字串全部接起來，再把這些都放到段尾，所以 `"a"`、`Tab()`、`"b"` 讀回來是「ab」加定位字元。現在與直接執行同一份 WordDSLSwift 腳本的結果相同：每個字串一個 run，這些元素放在它前面那個 run 裡。只有字串的段落，產生的操作不變。有這些元素的段落，`id:` 和前面的段落重複時報錯並指出兩處的行號，否則它的內容會蓋掉前面那一段。
- **整批套用很多 `insertTab`、`insertBreak`、`insertNoBreakHyphen` 時，時間不再隨段落數平方成長**（#288）。
- **CRLF 的腳本匯入得到空文件**（#292）— 換行是 CRLF 的腳本以前整份被當成一行註解，匯入得到空文件而且不報錯；現在與 LF 的腳本結果相同，錯誤的行號也相同。單獨的 CR 以 `TranscodeError.unsupportedSyntax` 拒絕並指出行號。
- **`.unknown` op 的 payload 鍵沒有跳脫**（#293）— 鍵含引號、反斜線或控制字元時，op log 與腳本的 `// @op` 行以前寫出不合法的 JSON，鍵含換行時後面的內容還會變成腳本程式碼。現在鍵與值用同一套跳脫；只含英數字與底線的鍵寫出的位元組不變。
- **slot 不再把跨段落的欄位切掉一半**（#295）— 指定的段落只有欄位的一部分（開頭、分隔或結尾在別段，包括只有指令文字的中間段）時，整段與清單的 slot 在匯出時以 `slotDesignationFailure` 拒絕；舊腳本匯入時，填的值與原文相同就照舊不動，不同則以 `rawSlotExecutionFailure` 拒絕。以前會留下沒有結尾或沒有開頭的欄位。
- **對已有字型的 run 設 `fontName` 沒有作用**（#294）— `RunProperties.merge(with:)`（`formatParagraph`、`updateStyle` 用它）只收到 `fontName` 時，現在會取代從檔案讀進來的 `rFonts`，結果與新建的 run 相同。同時給 `rFonts` 時仍以 `rFonts` 為準。
- **`EditError` 的 `localizedDescription` 寫出原因**（#286）— 以前只有「EditError error 4」，看不到是哪個操作、為什麼失敗。case 與 `Equatable` 不變。
- **對從磁碟開啟的文件呼叫 `appendParagraph` 時，只設 `fontName` 的 run 也會寫出 `w:cs`**（#287）— 以前少了這個屬性，阿拉伯文、希伯來文等複雜文字不會套用該字型。屬性順序是 `ascii eastAsia hAnsi cs`。
- **填 `// @slot-raw` 時，標籤不再套上待填空格的底線**（PsychQuant/macdoc#343）。官方表單常用一長串帶底線的空格標出填寫處，它往往是段落裡最長的 run，以前整段（含標籤）都套上它的格式。
  - 主格式改從含可見字元的 run 裡選；只有空白或底線字元（`_`、全形 `＿`）的 run 不參與。整段都是這種 run 時照舊取最長的。
  - 值裡連續 3 個以上的半形空格、而且不在值的開頭時，另成一個 run，格式取範本裡最長的帶底線空白 run；範本沒有這種 run 時不拆。
  - 值和原文相同時照舊一個位元組都不動。op-level slot 的規則不變。
- **腳本裡的跳脫字元緊鄰組合字元或 ZWJ 時，讀回的文字不再改變**（#285）。例如換行後接組合符號，以前讀回時換行會消失；文字以組合字元開頭時，匯出的腳本會匯不回來。
  - 3.22.0 匯出、文字以組合字元開頭的腳本，裡面的預設值在匯出時就已截短；這種腳本要重新匯出。
- **`Paragraph` 寫法不支援時，錯誤訊息說出真正的原因**（PsychQuant/macdoc#324）。內容和 `Paragraph(id: …) {` 寫在同一行、或帶了 `id:`、`style:` 以外的引數時，以前一律回報缺少 `id:`。
- **DocxForm：清理欄位所在的儲存格時，不再刪掉由樣式帶編號的空段落**（PsychQuant/macdoc#260）— `FormPlan.apply(toDocumentXML:stylesXML:)` 新增選填的 `stylesXML`：沿段落樣式的 `w:basedOn` 往上找，最近的 `w:numId` 不是 0 就保留那個段落。段落沒有指定樣式、或指定的樣式不存在時看預設段落樣式；段落自己的 `w:numPr` 優先。
  - **行為改變**：沒有給 `stylesXML`、或給的內容無法解析時，凡是指定了樣式的空段落都保留。封裝裡沒有 `word/styles.xml` 時請傳空的 `<w:styles>`。另新增 `DocxPackage.stylesPart`。
- **DocxForm：段落裡的內容控制項、`w:customXml` 與文字方塊裡的表格，不再讓整格略過清理**（PsychQuant/macdoc#261）。略過條件只看儲存格 block 層的 `w:tbl`、`w:sdt`、`w:customXml`。
- **讀 Strict 格式（ISO/IEC 29500-1）的 .docx 時，內文文字、字元格式與表格屬性不再消失**（#308）。Strict 文件的 `w:` 綁在 `http://purl.oclc.org/ooxml/wordprocessingml/main`；reader 有五處以命名空間比對時只認得 Transitional 的 URI，找不到 `w:t`、`w:rPr`、`w:tblPr` 的子元素，文字讀成空字串而不報錯。文字與字元格式從 v3.8.0 開始，表格屬性從 v2.0.0 就讀不到。
  - 這五處改用 `isWordprocessingMLNamespace`，兩個 URI 都接受（清單沿用 `PackageInspector.wordprocessingNamespaces`）。其他命名空間的 `t`、`rPr` 仍然不當成 WordprocessingML。
  - 編輯 Strict 文件的內文再存檔，文字留在原處，`word/document.xml` 的 `w:` 維持原本的 Strict URI。
  - 還沒有涵蓋的（#309）：Strict 專用的寫法讀不到，例如帶單位的長度（`w:w="250pt"`、`"100%"`）、`start`／`end` 對齊與縮排，被編輯到的段落或表格存檔後會少掉這些值；樣式、頁首頁尾、圖片與超連結的關聯也還沒有支援 Strict。
- **填寫 `// @slot-raw` 的段落時，表單標籤不再跟著套上待填空格的底線**（macdoc#343）。以前整段套用最長的 run 的格式，待填空格比標籤長時，標籤也加了底線。
  - 主要格式改取有可見文字的 run 中最長的一個；只有空白或 `_` 的 run 不算，除非整段都是。
  - 範本有帶底線、只含空白的 run 時，填入值裡連續 3 個以上的半形空格另成一個 run，套用最長的待填空格的格式；段首的空格當成縮排，不拆。全形空格與不斷行空格不在此列。所以填完的段落可以有好幾個 run，以前固定是一個。
- **slot 的填寫值含換行或 tab 時報錯，不再無聲寫成別的內容**（macdoc#325）。DSL、`appendParagraph`、`setRuns` 與 `// @slot-raw` 四種寫法都檢查 LF、CR 與 tab，錯誤指出 slot 名稱與行號，不附填寫的內容。沒有改過的預設值照樣可以重播：原文有換行或 tab 的段落，匯出時改用 `// @slot` 指示行並保留原文。
  - 解碼字串跳脫時逐 Unicode scalar 處理，`\n`、`\t` 後面接組合符號或 ZWJ 時不再變成一般文字（#285 的一部分；以組合符號開頭的字串仍無法匯入，但會報錯）。
- **`WordDSLSwift` 寫出的文字，頭尾有空白時 `<w:t>` 帶 `xml:space="preserve"`**（#259）。以前 DSL 建的 run 都不帶這個屬性，Word 會把 `<w:t>` 頭尾的空白去掉，所以段落裡格式不同的文字相鄰時（一般字接斜體、斜體接超連結）交界處的空格不見，字黏在一起。
  - DSL 建 run 的每一處（一般段落、Tab／換行／書籤所在的段落、超連結、表格儲存格）現在依 typed serializer 的同一條規則（頭或尾是空白，或有連續兩個空白）設定 `RunPayload.preserveSpace`。
  - **行為改變**：只有純文字、而文字符合上面那條規則的 DSL 段落（例如 `Paragraph { "  indented" }`、`Paragraph { "a  b" }`），op log 從一個 `appendParagraph(text:)` 變成 `appendParagraph(text: "")` 加一個只有一個 run 的 `setRuns`。這與 `ReverseExtractor` 對同一種 run 的寫法相同；`appendParagraph` 的 `text` 寫出的 `<w:t>` 沒有辦法帶屬性。不符合規則的段落（頭尾沒有空白，中間也沒有連續兩個空白）不變。空白的判定是 Swift 的 `Character.isWhitespace`。`setRuns` 以段落的 id 找段落，所以 id 是空字串、或與前面的段落重複時，仍用 `appendParagraph(text:)`：文字留在原來的段落，但沒有 `xml:space="preserve"`，頭尾的空白在 Word 裡一樣會被去掉。
  - 匯出 script 時，slot 指定的段落如果內容由後面的 `setRuns` 寫入，改以 `// @slot` 綁定那個 `setRuns`，預設值是原本的文字。以前這種段落只要能寫成 DSL，slot 就綁在空的 `appendParagraph` 文字上，呼叫端給的值會被 `setRuns` 蓋掉而沒有錯誤；格式混排的段落原本就有這個問題。內容由 `setParagraphContent` 寫入的段落（有 Tab、換行、超連結、書籤）沒有單一的文字可以替換，現在指定 slot 會擲出 `slotDesignationFailure`，以前是默默忽略給的值。
  - `mdocx` fixture 的 4 個對照檔（`02b-explicit-run-multi-format`、`04-mirrored-element-set`、`08-explicit-id-everywhere`、`12-hyperlink-url-anchor-mailto` 的 `.normalized.docx`）跟著更新；新舊之間只差 `word/document.xml` 裡多出來的 `xml:space="preserve"`。
  - 還沒有涵蓋的：`ScriptImporter.parse`（`.mdocx` 原始碼不經編譯、直接解析成 op log 的路徑）對純文字段落仍然輸出 `appendParagraph(text:)`，頭尾的空白一樣會被 Word 去掉。改它會讓 `ScriptExporter` 匯出、再解析回來的 log 與原本不同，這次沒有動。
  - 沒有改 `OperationReducer`：它也用在從既有檔案重建的路徑，在那裡自行推斷會讓重建結果與來源不再 byte-equal。
  - `Run.needsXMLSpacePreserve` 的存取層級從 internal 改成 `package`，讓 `WordDSLSwift` 可以用同一條規則；沒有增加公開 API。
- **腳本重播失敗的訊息提到某個 op 時，改用腳本裡的 `op_id` 與行號指出它**（#261）。`scriptPipelineExecute` 重播腳本時，每個 op 用的是當次產生的編號，失敗訊息回報的就是那個編號：它不在腳本裡，而且每次執行都不同。現在訊息裡的編號換成腳本自己的參照：`// @op` 那一行有寫 `op_id` 時是 `op <op_id> (script line N)`，沒寫 `op_id` 或是 DSL 敘述（`Paragraph(…) { … }` 以開頭那一行為準）時是 `op at script line N`。同一個 `op_id` 在腳本裡出現兩次時，回報的是實際失敗那一行。訊息本身沒有提到 op 的失敗（例如 carry 的 part 路徑不安全、comment id 重複、undo／redo 找不到目標）維持原樣，沒有行號。
  - 重播本身不變：仍用當次產生的編號套用，所以由編號衍生的內容（例如註解段落的 `w14:paraId`）與之前相同。錯誤型別仍是 `EditError.operationLogFailure`，只有 `underlying` 的文字不同。
  - `ScriptImporter.parse(source:)` 的結果不變；行號來自新的內部函式 `parseWithOrigins(source:)`。
- **腳本匯入時，slot 指示行寫錯或對不上就報錯，不再略過**（#95）：`ScriptImporter.parse(source:)` 以前遇到下列情況大多照常回傳結果，只是 slot 沒有套用；現在除另外註明的以外，都丟出 `TranscodeError.unsupportedSyntax`，附上行號與相關的 slot 名稱或 paraId。
  - 指示行本身：`// @slot` 少了名稱或 paraId（`// @slot-raw` 原本就會報錯）；兩行指示行綁到同一個 paraId（同一個 slot 名稱綁到不同段落仍然可以，每個段落都套用同一個值）；`// @` 開頭但不是 `op`、`slot`、`slot-raw` 的行。`// @` 這個前綴保留給指示行，讀不懂就拒絕，不再當成一般註解。只寫 `// @op`、後面沒有 JSON 的行改丟 `malformedRawOp`。這三個關鍵字前面的空格寫錯（`//@op`、`//  @slot`）也拒絕，以前會當成註解略過；`///` 與其他註解照舊略過。
  - 三處名稱要對得上：`makeDocument` 的每個參數都要有呼叫處的引數，並且要有 `// @slot`／`// @slot-raw` 指示行綁定它，或有段落內文引用它，否則報錯並寫出參數名；指示行寫的名稱、呼叫處的引數都必須是 `makeDocument` 的參數；參數或引數不可重複。
  - `// @slot` 指到的段落在腳本裡沒有可替換的文字（沒有該 paraId 的頂層 `appendParagraph`，也沒有帶 run 的 `setRuns`）時報錯，以前是原樣通過。
  - 填入的值會被蓋掉時報錯。段落內文已經引用 slot、又有指示行綁定同一段落時拒絕。slot 寫入之後，腳本裡還有 `setRuns`、`setText`、`setParagraphContent`、`removeParagraph` 或 `removeNode` 直接作用在同一個段落（以 `w14:paraId` 指定、沒有被 undo）時也拒絕；例外是沒有東西會遺失的情況：指示行的 slot 值與原文相同，或內文引用的 slot 值是空字串。只看這五種 op；作用在段落裡某個 run、或段落外層元素的 op 不檢查。
  - **錯誤 case 改變**：`// @slot-raw` 的 slot 在呼叫處沒有引數，或名稱沒有宣告為 `makeDocument` 的參數時，以前就會失敗，丟的是 `rawSlotExecutionFailure`（未宣告但呼叫處有引數時則會套用）；現在改丟 `unsupportedSyntax`。依 case 分支處理錯誤的呼叫端要留意。
  - 匯出端同步修正，讓匯出的腳本符合上述規則，填入的值也確實進到文件：
    - 段落的文字在後面的 `setRuns` 裡（例如只有部分文字加粗、沒有其他段落屬性的段落）時，以前輸出成內文引用、預設值是空字串，填了值也會被 `setRuns` 蓋掉；現在改用 `// @slot` 指示行，預設值是看得到的文字。
    - `source: .word` 的單純段落以前會輸出一個沒有任何東西使用的參數，現在改用 `// @slot` 指示行。
    - slot 不會綁到已經被 undo 的 `setRuns`。
    - 無法填入的 slot 改丟 `slotDesignationFailure`：同一個 paraId 有兩個以上的頂層段落（以前會把第一段的文字寫進每一段，不填值也會；先刪除再以同一個 paraId 新增的段落只算新的那一個）、段落沒有可替換的文字、最後的內容來自後面的 `setText`／`setParagraphContent`（例如帶書籤的段落）或段落後來被刪除、paraId 是空字串、slot 名稱或 paraId 有指示行寫不進去的內容（頭尾空白、任何換行或控制字元；單獨的 `\r` 也會結束 `//` 註解，後面的字會變成腳本裡的程式碼）。
    - 沒有指定 slot 時，匯出結果不變。
  - **以前匯出的腳本**：沒有 slot 的，以及 `ReverseExtractor` 產生的 log（`macdoc word reverse`、`export_script` 的預設路徑）匯出的帶 slot 腳本，照常可以匯入。下列四種帶 slot 的腳本現在會被拒絕，要重新匯出；前兩種的 slot 本來就沒有作用，填什麼都不會進到文件；第三種會蓋掉其他段落的文字；第四種分不出換行是原文還是填寫的內容（macdoc#325）：
    - 用 3.22.0 或更早版本，從 `source: .word` 的 log（例如 `apply(operations:source: .word)` 或同等的 sidecar）對單純段落指定 slot 匯出的腳本。
    - 用 3.22.0 或更早版本，從後面還有 op 蓋掉同一段落的 log 匯出、而且內文引用的預設值不是空字串的腳本。
    - `// @slot` 指到的 paraId 有兩個以上段落的腳本。內文引用同一個 slot 的兩個段落（`Paragraph(…) { slot }` 寫兩次）仍然可以匯入，兩段都套用同一個值。
    - slot 寫在 `Paragraph` 內文、預設值含換行或 tab 的腳本，即使沒有改過值。
- **XML 空白的判定改成逐 Unicode scalar，不再漏掉 CRLF**（#256、#257）。Swift 把 CR LF 當成一個 `Character`，它不等於 `" "`、`"\t"`、`"\n"`、`"\r"` 中的任何一個，逐 `Character` 比對這四個會漏掉它（與 #163 同一個成因）。新增內部的 `Character.isXMLWhitespace`（U+0020、U+0009、U+000A、U+000D，逐 scalar），下列三處改用它：
  - `OperationReducer.setFragmentText`：`setRunFormatInRange` 拆開 run 之後，頭或尾是 CRLF 的片段現在也帶 `xml:space="preserve"`（#256）。頭尾改看第一個與最後一個 scalar，所以「空格加組合符號」開頭的片段也算。
  - `WhitespaceOverlay`：`<w:t`、`<w:delText` 後面直接接 CRLF 時現在被認成標籤名稱的邊界。以前這個元素不被計數，同一個 part 裡它之後的保留空白序號都錯位一格（#257）。
  - `BodySurgery.repairNamespaces`：開始標籤名稱後面是 CRLF 時，`xmlns:*` 宣告現在插在名稱後面。以前會越過 CRLF，插到後面第一個空格、`/` 或 `>` 的位置，那個位置可能在屬性值裡（#257）。
  - #257 列的其餘各項都在 `RawChannelSlotSurgery.swift`，以 #163 的改動為前提，這一版沒有處理。
- **`insertNode` 與 `insertSiblingAfter` 插入的 XML 寫出時可能變成別的內容**（#288）— 節點記著它在暫存字串裡的位置，寫檔時卻拿去讀文件的位元組。這類操作是整批的最後一個時才會發生：丟出 `sourceRangeOutOfBounds`，或寫入錯誤的文字而不報錯。
- **檔案裡的 id 是 `Int.max` 時，配新的 id 不再讓行程結束**（#232）。留言、腳註、尾註、content control、編號定義的配號都是「檔案裡最大的 id + 1」；id 來自檔案，最大值是 `Int.max` 時整數溢位會 trap，宿主行程（例如 che-word-mcp）連同所有開著的文件一起結束。PsychQuant/che-word-mcp#275 只處理了 revision id。
  - `nextCommentId()`、`nextFootnoteId()`、`nextEndnoteId()`、`allocateSdtId()`、`Numbering.nextAbstractNumId`、`Numbering.nextNumId` 改用同一條規則：最大的 id 小於 `Int.max / 2` 時仍是 `max + 1`（id 都不是負數時，配出來的值與以前相同；全部是負數時現在從 1 開始，`abstractNumId` 從 0）。有 id 大於等於 `Int.max / 2` 時，不把這些 id 算進最大值，從其餘 id 的最大值之後接著配，並跳過已經被使用的值。
  - 同一個寫法的另外兩處一併處理：讀檔時校正書籤計數器（書籤 id 是 `Int.max` 的檔案以前一讀就 trap，現在略過這種 id，計數器從一般範圍的最大 id 之後開始），以及 `rId` 配號（`rId9223372036854775807`；寫檔時與編輯時新增關聯都經過同一個配號器）。
  - `addHeaderOfType`、`cloneHeaderForSection` 用檔名 `headerN.xml` 的 `N` 算下一個索引，也改用同一條規則。
- **`wrapCaptionSequenceFields(insertBookmark: true)` 的書籤標記跟著 SEQ 欄位走**（#24）。包住 SEQ 欄位的 `<w:bookmarkStart>`／`<w:bookmarkEnd>` 兩個 run 原本沒有繼承來源 run 的 `position`。從檔案讀進來的段落，run 都帶 `position`，寫出時依它排序，沒有 `position` 的標記會被排到段落最後，書籤就不再包住欄位（與 PsychQuant/che-word-mcp#267 修掉的 SEQ run 問題同一類）。現在兩個標記 run 與 SEQ run 一樣繼承來源 run 的 `position`。
  - 程式建立的段落（run 沒有 `position`）輸出不變。
- **tree／op-log 路徑改顏色時，一併移除 `<w:color>` 上的 theme 色**（#225）。`.setRunFormat` 的顏色原本只改既有 `<w:color>` 的 `w:val`，節點上的 `w:themeColor`／`w:themeTint`／`w:themeShade` 留著；Word 以 theme 色優先，所以原本帶 theme 色的 run 改色後畫面上沒有變化。現在設 `w:val` 時移除這三個屬性，與 typed 路徑 `RunProperties.color` 的規則（#223）一致。
  - `<w:u>` 上底線自己的 theme 色不受影響；不改顏色的 `.setRunFormat` 也不動 theme 色。
- **追蹤修訂的設定改用 `<w:trackRevisions/>` 讀寫**（#227）。以前讀寫的是 `<w:trackChanges/>`，WordprocessingML 沒有這個元素（設定是 `w:trackRevisions`，ECMA-376 Part 1 §17.15.1.90）。結果是兩個方向都看不到對方：Word 存成審閱模式的文件讀進來是「沒有追蹤」，`enableTrackChanges()` 之後存的檔案在 Word 裡追蹤修訂是關的。
  - 讀：`<w:trackRevisions>` 存在時由它的值決定（`w:val="0"`／`false`／`off` 是關）；不存在時才看舊的 `<w:trackChanges>`，所以舊版存的檔案仍讀成有追蹤。
  - 寫：寫 `<w:trackRevisions/>`，放在 `CT_Settings` 規定的位置（`revisionView` 之後、`doNotTrackMoves` 之前）。`trackRevisions` 排序用的後繼元素表依 `wml.xsd` 補齊；以前 66 個裡少了 28 個，來源檔裡旗標之後第一個出現的元素不在表裡時會插錯位置。`evenAndOddHeaders` 的那張表這次沒有動。
  - **行為改變**：Word 存成審閱模式的文件，`isTrackChangesEnabled()` 現在是 true；以前因為讀成 false 而丟出 `trackChangesNotEnabled` 的操作，現在會執行並產生 revision。這種文件沒有呼叫過 `enableTrackChanges(author:)`，revision 的作者是預設的 `Unknown`。
  - 舊檔的轉換：只有 `<w:trackChanges/>` 的檔案，`settings.xml` 下一次被重寫時（改追蹤設定或 `evenAndOddHeaders`）會換成 `<w:trackRevisions/>`。用 `DocxWriter.write(_:to:)` 存檔而沒有動到設定時不會重寫，舊元素留著；`DocxWriter.writeData(_:)` 每次都重寫所有 part，舊元素一律換掉。`settings.xml` 被重寫而追蹤是關的時候，明寫為關的 `<w:trackRevisions w:val="0"/>` 會被拿掉（沒有這個元素就是關）。
- **`getImages()` 回報表格、區塊層內容控制項、超連結、簡單功能變數裡圖片的實際尺寸**（#136）。尺寸查找原本只看頂層 body 段落的 run，表格儲存格（含巢狀表格）、區塊層內容控制項、超連結、`<w:fldSimple>` 裡的圖片一律是 `0x0`，和 body 沒有引用的圖片分不出來。現在先走訪一次 `word/document.xml` 的所有段落建索引再查表。
  - header／footer／註腳不在走訪範圍：它們有各自的 rels，同一個 rId 指的是別的東西。
  - 同一張圖被引用多次時的取法不變（段落內取第一個，段落之間取文件順序最後一個）。
  - 還沒有涵蓋的：段落層內容控制項與 `<mc:AlternateContent>` 裡的圖片（內容是原始 XML 字串，沒有 `Drawing`），以及 tree-backed 讀法（`wireTreeBackedViews: true`）下段落的 `runs` 不帶 `drawing`，這幾種尺寸仍是 `0x0`。
  - `updateImage`、`setImageStyle`、`deleteImage` 找圖片的範圍這次沒有動。
- **byte-mismatch 的診斷字串不再帶文件內容**（#94）。`ReverseExtractor.byteMismatchLocator` 原本把來源與重建結果在第一個差異點前後各 24 bytes 原樣放進 `FormGap.xmlPath`，測試失敗訊息也會印出來，私有文件的文字可能因此進到 log。現在只回報結構：`byte@<offset> src-len=<n> out-len=<m> src=<元素路徑> (<位置種類>) out=<元素路徑> (<位置種類>)`。
  - 元素路徑由元素名稱與同名兄弟的序號組成（例如 `/w:document[1]/w:body[1]/w:p[3]/w:r[2]/w:t[1]`），差異落在屬性裡時加上屬性名稱（`/@w:val`）。位置種類是 `text`、`start-tag`、`attribute-value`、`end-tag`、`comment`、`cdata`、`processing-instruction`、`declaration`、`markup-boundary`、`end-of-data` 之一。
  - 文字、屬性值、註解、CDATA、處理指令的內容都不會出現。名稱只要含 `A-Z a-z 0-9 _ . : -` 以外的字元，或長度超過 64 bytes，就寫成 `?`。
  - **行為改變**：`xmlPath` 仍以 `byte@<offset>` 開頭，但後面不再有 `src=…` `out=…` 的原文片段；解析這個字串的呼叫端需要調整。
- **讀進來的原樣 XML（OMath 等）重新輸出時，空元素不再被展開成長形式**（#220）：reader 用 `XMLElement.xmlString` 擷取原樣保留的子樹，Foundation 會把 `<w:rFonts …/>`、`<w:i/>` 這類空元素寫成 `<w:rFonts …></w:rFonts>`。含 OMath 的段落只要被重新序列化，數學式裡的每個空元素都變成長形式，檔案變大，也和 Word 的輸出不一致。現在所有原樣擷取（OMath、smartTag、customXml、內容控制項內容、未辨識的子元素等）都以 `.nodeCompactEmptyElement` 輸出，空元素維持自閉合。有內容的元素不受影響。反過來，來源裡寫成 `<a></a>` 的空元素，在段落被重新序列化時會變成 `<a/>`（以前是 `<a/>` 變成 `<a></a>`）；沒有被改動的段落走位元組保留的路徑，不受影響。
  - 讀公式文字的 `OMMLParser` 一併調整，`<m:sub/>` 與 `<m:sub></m:sub>` 都讀成空欄位。它以前只認得長形式，遇到自閉合的空欄位會拿到內層公式的同名欄位：隱藏上下限的 `∑xᵢ` 會讀成 `∑ixi`，全文擷取、文字定位與取代都受影響。現在每個欄位只取自己的直接子元素，根號也只看自己的 `m:radPr` 有沒有標 `m:degHide`。
  - 順帶的行為改變：巢狀下標 `(xᵢ)ⱼ` 的文字從 `xii` 變成 `xij`；檔案裡標了 `<m:degHide m:val="1"/>` 但仍留著內容的根次，不再出現在公式文字裡。
- **`XmlTreeReader` 接受 XML 1.0 允許的非 ASCII 名稱字元**（#126）：元素名稱、屬性名稱、命名空間前綴與 PI target 以前只認 ASCII，遇到合法的 Unicode 名稱（例如 `<é.math:oMath xmlns:é.math="…">`）就在第一個 UTF-8 位元組丟出 `unexpectedCharacter`。`document.xml` 內文含這種名稱的檔案，`DocxReader.read` 讀不進來，存檔時 writer 重新剖析序列化結果也會失敗。
  - reader 現在在名稱裡逐一解碼 UTF-8 scalar，依 XML 1.0 第五版的 `NameStartChar`、`NameChar` 範圍判斷。ASCII 名稱走原本的路徑，行為不變。位移與 `sourceRange` 仍以位元組計；名稱存成解碼後的字串，重新輸出時與來源位元組相同。
  - 仍然會被拒絕的：不在上述範圍內的字元（例如 `×`、全形空白）；只能出現在非首位的字元放在名稱開頭（例如組合符號 U+0301、`·`）；名稱裡不合法的 UTF-8（沒有前導位元組的 continuation byte、截斷、overlong、surrogate、超過 U+10FFFF）。
  - 名稱改為逐碼位比較：結尾標籤必須與起始標籤逐碼位相同，命名空間前綴也逐碼位區分。Swift 的 `String ==` 把 `é` 的合成形（U+00E9）與分解形（U+0065 U+0301）視為相等，XML 不這樣比。前綴與 local name 改以 `:` 這個碼位切分；原本以 `Character` 找冒號，冒號後面接 U+200D 這類會併入同一個字位的名稱字元時找不到。
  - **行為改變**：名稱裡出現不合法的 UTF-8 時，`unexpectedCharacter` 回報的字元是 U+FFFD，位移指向第一個出錯的位元組，`errorDescription` 會寫明可能是 UTF-8 編碼的問題。以前回報的是把該位元組當成 Latin-1 讀出來的字元（例如 `Ã`）。其他位置遇到非 ASCII 字元時，回報的是整個字元，不再是它的第一個位元組。PI target 後面不留空白、直接接不合法 UTF-8 的 PI，以前會被接受，現在是錯誤。
  - 已知限制：非 ASCII 前綴宣告在 part 根元素（`<w:document>`、頁首、頁尾、註腳、尾註的根）上時，`DocxReader.read` 仍然拒絕。根元素屬性名稱另有一道只收 ASCII 的檢查（`DocxReader.validateAttrName`，XML 強化時加的），這次沒有動。宣告在內層元素上的可以讀。
  - 範圍：只改 reader 讀名稱的部分。文字節點與屬性值裡不合法的 UTF-8 仍以 U+FFFD 取代。`XmlNode`、`XmlAttribute` 上以 `String ==` 比對名稱的查詢（例如 `attributeValue(prefix:localName:)`）仍然不分合成形與分解形。
- **`replaceContentControlContent` 依 namespace 判斷結構元素，並拒絕解析不了的片段**（#254）：寫入前的檢查原本是對內容原文找 `<w:sdt`、`<w:body`、`<w:sectPr` 三個子字串，看的是 prefix 的文字。以 `<w:` 開頭的內容會被 writer 原樣寫進 `<w:sdtContent>`；這種片段只要在後面改用另一個綁到 WordprocessingML namespace 的 prefix（例如 `<w:p/><x:sdt xmlns:x="…/wordprocessingml/2006/main">`），或用預設 namespace，結構元素就能寫進去；標籤不平衡的片段（例如 `<w:p/></w:p><w:p>`）也照樣寫入，`document.xml` 因此不是 well-formed。
  - 檢查跟著 writer 的分法走，兩邊共用同一個判斷（`ContentControl.isMarkupContent`）：以 `<w:` 開頭的內容是 XML 片段，會原樣寫入；其餘是純文字，由 writer 跳脫後包成 `<w:p><w:r><w:t>`。
  - 片段放進一個合成的外層元素再做 namespace-aware 解析。外層的 namespace 宣告取自 writer 替這份文件寫出的 `<w:document>` open tag：`documentRootAttributes` 裡所有的 `xmlns` 與 `xmlns:*`，加上 root 沒有宣告時 writer 一定會補的 `w`（transitional 的 WordprocessingML namespace）與 `r`。
  - 結構元素是 local name 為 `sdt`、`body`、`sectPr`，而且符合下列任一條件的元素：namespace 是 WordprocessingML（transitional 或 strict），不論用哪個 prefix；或者字面上寫成 `w:` prefix，不論 `w` 綁到哪個 namespace。這種元素不論在哪一層都丟 `WordError.disallowedElement`。保留字面 `w:` 這一條，是因為本套件的 reader 只看 local name 辨認元素，`<w:sdt xmlns:w="urn:…">` 寫進去之後，下次讀回來就是一個巢狀的內容控制項。錯誤裡的名稱維持 `w:sdt`、`w:body`、`w:sectPr`，回報的是文件順序上的第一個。開頭的 XML 宣告仍然回 `disallowedElement("<?xml")`。
  - 片段解析失敗丟既有的 `WordError.parseError`，沒有新增 error case：不平衡的標籤、寫出後的 root 與片段都沒有宣告的 prefix、不合法的限定名稱（例如 `w:a:b`）、片段中間的 XML 宣告、未定義的 entity。prefix 沒有宣告時，訊息會寫出是哪一個 prefix，呼叫端要在片段裡自己宣告。
  - 純文字不做 XML 解析：`Tom & Jerry`、`a < b` 這類內容和以前一樣收下，寫出時由 writer 跳脫。文字裡出現 `<w:sdt`、`<w:body`、`<w:sectPr` 字樣時，和以前一樣回 `disallowedElement`。不是以 `<w:` 開頭的標記（開頭有空白、第一個元素用別的 prefix）對 writer 來說也是文字，會被跳脫成看得見的文字，不會破壞 `document.xml`，所以照舊收下；要寫入標記，內容必須以 `<w:` 開頭。唯一的例外是以結束標籤開頭的內容（例如 `</w:p><w:p>`）：那只可能是切錯位置的片段，現在回 `parseError`，不再被當成文字寫進去。
  - **行為改變**（只發生在以 `<w:` 開頭的片段）：
    - `w:sdtPr`、`w:sdtContent`、`w:sdtEndPr`、`w:bodyDiv` 這類只是名稱開頭相同的元素不再被誤擋；註解、CDATA、文字、屬性值裡出現的 `<w:sdt` 也不再被當成元素。
    - 過去會被收下的不平衡片段與未宣告 prefix 的片段現在被拒絕，那種片段寫進文件本來就不是 well-formed。
    - 先看整個片段能不能解析，再回報結構元素：沒有關閉的 `<w:sdt>` 以前回 `disallowedElement("w:sdt")`，現在回 `parseError`。
  - 程式建立的文件（`documentRootAttributes` 是空的）以 writer 實際寫出的 root open tag 當作 namespace 脈絡，所以 `r:`、`w14:` 這些 writer 會宣告的 prefix 在片段裡可以直接使用。從檔案讀進來的文件，root 沒有宣告 `r` 時片段同樣可以直接用 `r:`；`w14` 只有在文件的段落帶 `w14:paraId` 時 writer 才會補宣告，所以不算在內，片段要用就得自己宣告。
  - doc comment 原本把這項檢查稱為 whitelist，改成實際的規則：只擋三個結構元素的禁止清單，加上片段必須能解析。
- **`FieldParser.parse(paragraph:)` 現在也回報超連結、`w:fldSimple`、`mc:AlternateContent` 的 fallback、行內內容控制項（SDT）裡的欄位**（#26）：以前只掃段落的直屬 run，這四種位置裡的欄位（例如包在超連結裡的 `SEQ`，或 `<w:fldSimple w:instr=" SEQ Table \* ARABIC ">`）完全不會出現在結果裡。
  - 新增 `ParsedFieldLocation`（`.paragraphRun`、`.hyperlinkRun(hyperlinkIndex:)`、`.fieldSimple(index:)`、`.alternateContentFallbackRun(alternateContentIndex:)`、`.contentControl(index:)`）與 `ParsedField.location`。`ParsedField` 的初始化式多一個參數 `location`，預設值是 `.paragraphRun`，既有呼叫端不用改。
  - **呼叫端要注意**：`startRunIdx`、`endRunIdx`、`cachedResultRunIdx` 是相對於 `location` 所指的 run 陣列，只有 `.paragraphRun` 的索引才能拿去索引 `Paragraph.runs`。`fldSimple` 沒有 `fldChar` run，起訖索引是 `-1`，`cachedResultRunIdx` 指向 `fieldSimples[index].runs` 裡第一個有文字的 run；內容控制項的內容是 XML 字串而不是 run，起訖索引是 `-1`，`cachedResultRunIdx` 是 `nil`。
  - 回傳順序是 `Paragraph.toXML()` 輸出子元素的順序：reader 記了來源位置的子元素依位置排，由 API 建立、沒有位置的排在後面。只有直屬 run 的段落，結果與以前相同。
  - `mc:Choice` 不解析：它與 fallback 是同一份內容，兩邊都回報會把一個欄位算成兩個。巢狀在行內內容控制項裡的內容控制項也會掃，回報的是外層控制項的索引。
  - `updateAllFields` 的結果不變：只有直屬 run 的 `SEQ` 會計數與改寫，這四種位置裡的 `SEQ` 仍然不計數、不改寫。以前是解析不到，現在是解析到之後略過，避免把容器內的索引當成段落直屬 run 的索引去改寫。
  - 還沒有涵蓋的：超連結或 `fldSimple` 裡不是 run 的子元素（例如超連結裡的 `w:fldSimple`），以及內容控制項內容裡的 `w:fldSimple`。
  - 行內內容控制項的內容裡，一個欄位的指令被 Word 拆成多個 `w:instrText` run 時，現在合併成一個欄位回報（以 `fldChar` 的 begin 到對應的 end 為界，巢狀欄位各自獨立）；不在任何 begin 到 end 範圍內的 `w:instrText` 仍是一個元素一筆。
  - 自我結束的 `<w:instrText/>` 不再被當成起始標籤而把後面的內容吞成指令。這一項也影響段落直屬 run 的欄位（#26 之前就有的路徑）。
- **讀進來的文件重寫 `word/_rels/document.xml.rels` 時，保留來源的超連結關係**（#246）：以前只要這個 rels part 被重寫（刪圖、插圖、加頁首頁尾、把它標成 dirty，或用 `DocxWriter.writeData` 輸出），來源的超連結關係會全部消失，`document.xml` 裡的 `<w:hyperlink r:id="…">` 卻還指著它們，變成懸空參照。原因是 writer 把超連結型別當成自己管理的型別，typed model 沒列出的列一律丟掉，而 reader 從來不填 `WordDocument.hyperlinkReferences`。
  - reader 現在把來源的超連結關係填進 `hyperlinkReferences`。目標沒有改變的來源列照原樣輸出，屬性順序、跳脫寫法、有沒有 `TargetMode` 都不變；用 `updateHyperlink` 改過網址的列才依 typed model 重寫。
  - 用 `deleteHyperlink` 刪掉來源的超連結時，對應的關係列跟著移除；同一個關係還有其他正文超連結在用時則保留。
  - 新增超連結的關係 id 改由頁首、頁尾、圖片共用的配號器產生，不會撞到來源已經用掉的 id。從零建立、沒有頁首頁尾與圖片的文件，第一個超連結仍是 `rId4`（有編號定義時是 `rId5`）；刪過超連結之後再新增，或中途才加入編號定義時，拿到的 id 可能和以前不同。
  - `addHeaderOfType` 與 `cloneHeaderForSection` 也改用同一個配號器。以前固定給 `rId(1000 + 頁首序號)`、不檢查是否已被使用；超連結改用配號器之後，在兩次加頁首之間插入的超連結會拿到下一個頁首要用的 id，存檔時因 id 重複而失敗。**行為改變**：這兩個方法給的頁首 id 不再從 `rId1001` 起跳；從零建立的文件，`addHeaderOfType` 加的第一個頁首是 `rId4`（有編號定義時是 `rId5`）。
  - **行為改變**：讀檔後 `hyperlinkReferences` 不再是空陣列，`WordDocument` 的 `==` 也會比到它。對讀進來的文件刪除頁首、頁尾、註腳、尾註裡的超連結時，不再順帶清掉 `hyperlinkReferences` 裡同 id 的項目；那個項目是正文自己的關係，各 part 的 id 互不相干。
  - 已知限制：strict 命名空間的超連結關係不列入 `hyperlinkReferences`，照舊原樣保留，`updateHyperlink` 改不到它的網址。多個超連結共用同一個關係時，對其中一個改網址，其他的會一起改。刪除超連結時只看其他正文超連結有沒有在用同一個關係；如果還有原樣保留的 raw 元素（例如包在 `w:ins` 裡的超連結）在用，關係列仍會被移除。
- **寫出的 part 用到 `w14:` 這類前綴、根元素卻沒有宣告時，寫出前在根元素補上 `xmlns` 宣告**（#90）：來源的 `document.xml` 根元素沒有 `xmlns:w14`（pandoc、python-docx、LibreOffice 產生的檔案常見）時，`appendParagraph` 走 op-log 路徑新增的段落帶 `w14:paraId`，存出的 `document.xml` 命名空間不合法（expat 回報 unbound prefix）。以 `golden-corpus/vml-rich.docx` 重現：讀檔、`appendParagraph`、存檔，新段落有 `w14:paraId`，根元素沒有宣告。同一類問題另有三處：API 建立的頁首、頁尾放進帶 `w14:paraId` 的段落；文件根元素的補宣告判斷看不到巢狀表格裡的段落；也看不到 raw block element 的 XML。
  - 現在由同一個 helper（`NamespaceDeclarationRepair`）在寫出前檢查序列化後的內容：元素名或屬性名用到的前綴，在使用處沒有任何宣告，而且是 `WordDocument.standardWordNamespaces` 已知的前綴（`w14`、`w15`、`mc`、`wp`、`a`、`pic`、`m`、`v`、`o`、`w10` 等）時，在根元素最後一個 `xmlns` 宣告後面補上。套用位置：`DocxWriter` 在這次存檔重寫的 XML part（typed writer 的輸出、保留來源根元素的 surgical writer、op-log 更新過的 tree 都從 tree 序列化，經過同一處；原樣保留的 part 與媒體檔不經過）；`writeAuthoringPackage` 的 `document.xml`、`styles.xml`、`comments.xml`；`Header`、`Footer`、`FootnotesCollection`、`EndnotesCollection` 的 `toXML()`。
  - 判斷依解析後的結構，不是字串比對：文字內容、屬性值、註解裡的「w14:」不算使用；前綴已在較內層元素宣告（surgical writer 與 graft 路徑宣告在段落本身）也不算缺漏。沒有缺漏的 part 位元組不變；根元素已有宣告時不會重複加；`mc:Ignorable` 不新增也不修改。
  - **行為改變**：來源檔本身就有未宣告的前綴時，該 part 被重寫的那次存檔會順帶補上宣告。overlay 模式下沒有改動的 part 仍原樣保留。
  - 已知限制：表裡沒有的前綴（`w16cid`、`w16se`、`wp14` 等）不會補；宣告只加在寫出的位元組上，記憶體中的 tree 不變；`getAllParagraphs()` 的走訪範圍不變（仍不進巢狀表格）。
- **`insertTextAsRevision` 的新字寫在指定位置並包在 `<w:ins>` 內**（PsychQuant/che-word-mcp#276）。新 run 在
  `paragraph.runs` 裡的位置一直是對的，但從檔案讀進來的段落依來源位置輸出，新 run 沒有來源位置，於是被放到段尾、
  在修訂分組之外輸出——沒有 `<w:ins>`，存檔重開後修訂也不見。現在新 run 取相鄰 run 的位置；附加在最後一個有來源
  位置的子元素之後時，取比它大的位置。沒有來源位置的 run 走的輸出路徑過去也不分組，現在同樣包進修訂。
- **三個文字修訂產生器（插入、刪除、搬移）使用同一套偏移規則與拒絕條件**（che-word-mcp#276 決定 2，與讀取工具
  顯示的文字一致）：已插入的字算、已刪除／搬出的字不算，行內方程式算它的可見文字。過去檔案讀進來的刪除 run 不帶
  文字、同一 session 內做的刪除卻帶，存檔重開前後同一偏移指向不同位置。插在刪除邊界時新字放在刪除之後；插在欄位
  結果的結尾時放在欄位之後（放在結果裡，欄位更新時會被清掉）。所有拒絕都在改動任何內容之前決定，段落維持原樣：
  - 位置或範圍落在追蹤插入或搬移內部（含同一修訂兩個 run 之間的邊界）——不再把別人插入的字搬出他的修訂；巢狀修訂
    留待 che-word-mcp#293；
  - 刪除範圍嚴格內含零長度 run（複合欄位的 `fldChar`／`instrText`、註腳與註解參照、tab、換行、另一筆刪除）——
    過去這些 run 被未追蹤地丟掉，交互參照欄位只剩孤立的 `end`；範圍邊上的零長度 run 照常保留；
  - 範圍碰到、或位置會切開含非文字內容（tab、換行、欄位字元、圖、方程式）的 run——過去切開會把這些內容複製到每一段；
    Word 的 `<w:lastRenderedPageBreak/>` 只是排版快取，不擋切開，只留在第一段；
  - 空範圍（`start == end`）——過去回傳一個存檔後不存在的 id；
  - 段落含有以 raw XML 保存的追蹤修訂（包著超連結、欄位等）或 run 之外的方程式——它們的文字偏移定址不到。
- **`moveTextAsRevision` 改用同一套規則**：來源範圍依刪除規則、目標位置依插入規則，兩者都先檢查；搬過去的字保留
  原本的格式，寫在指定位置的 `<w:moveTo>` 內。
- **行為改變**：讀取工具在 session 內也顯示「全部接受」的文字（PsychQuant/che-word-mcp#276）：段落文字（`getText()`／`flattenedDisplayText()`）不含已刪除
  與已搬出的 run，與檔案讀進來的刪除一致，所以呼叫端讀到的偏移就是產生器使用的偏移。
- 三個產生器記錄的 `Revision.paragraphIndex` 是段落的扁平索引（過去一律 0；accept／reject 已改依 id 找段落，
  這個值現在用於顯示）。
- **`<w:u>` 的顏色與 `<w:szCs>` 自己的值在存檔後保留**（PsychQuant/che-word-mcp#277）— 以前 `<w:u>` 只留 `w:val`，顏色與佈景主題色不見；`w:szCs` 一律寫成 `w:sz` 的值，只有 `w:szCs` 的 run 則整個不見。
  - 改底線樣式時顏色照舊；拿掉底線時一起拿掉。指派 `fontSize` 仍然同時改兩者。
  - typed 欄位放不下的值（`wavyDouble` 等底線、`12pt` 這種寫法的字級）以原來的 XML 保留，直到那個欄位被指派。
  - **行為改變**：來源只有 `<w:sz>` 時，存檔不再補上 `<w:szCs>`。
- **run 裡的子元素依來源順序寫回**（PsychQuant/che-word-mcp#297）— 以前一律寫成圖、文字、其他元素：`<w:lastRenderedPageBreak/>` 跑到文字後面，`a<w:br/>bc` 寫成 `abc<w:br/>`。只改了文字、而文字原本在同一處的 run 也維持順序。
  - **行為改變**：同時有圖與文字的 run 兩者都寫出；以前只寫圖，文字不見。
  - 刪除或帶格式變更紀錄的 run 現在也保留 `w:rsid*`，文字只在需要時寫 `xml:space="preserve"`。
- **檔案裡的格式變更紀錄（`<w:rPrChange>`、`<w:pPrChange>`）在編輯同一段後仍在**（PsychQuant/che-word-mcp#279、PsychQuant/che-word-mcp#284）— 以前讀得到修訂，卻沒有接回 run 與段落，那一段重寫時紀錄就消失。插入、刪除、搬移裡的 run，以及超連結、欄位、段落標記的格式變更也保留。
  - 這個函式庫自己產生的 `<w:pPrChange>` 不再寫入段落標記的格式（`CT_PPrBase` 不允許）。
- **修訂的屬性與日期照來源寫回**（#231）— 模型沒有的屬性（例如 `w16du:dateUtc`）保留；沒有日期的仍然沒有；秒數帶小數的日期讀得懂，不再變成現在的時間。作者或日期被改過時才用新的值寫。
- **拒絕從檔案讀進來的刪除時，文字恢復成一般文字**（PsychQuant/che-word-mcp#291）— 以前留下 `<w:del>` 外面的 `<w:delText>`，不合 schema，Word 也不顯示。刪掉的欄位代碼與包在超連結外的刪除也一樣處理。
- **拒絕格式變更時恢復原來的格式**（PsychQuant/che-word-mcp#288）— run 與段落都是；以前只拿掉紀錄，等於接受。段落標記的格式與分節符不在 `<w:pPrChange>` 裡，維持不變。
  - **行為改變**：同一個 run 或段落再做一次追蹤的格式變更時，新的紀錄取代舊的，並沿用最早的格式；被取代的修訂不再列出。
- **接受或拒絕搬移時兩半一起處理**（PsychQuant/che-word-mcp#289）— 文字只留在一處，範圍標記與被搬移的段落標記也一起處理。以前兩處都留下文字。Word 的兩半以範圍名稱配對；沒有範圍標記的，以相同作者、日期與文字配對，配不到時只處理指定的那一半。
  - **行為改變**：處理其中一半之後，另一半的 id 也不在清單裡了。
- **全部接受／全部拒絕處理段落標記、表格列與各種格式變更紀錄，並回報沒有處理的**（PsychQuant/che-word-mcp#323）— 以前略過這些卻不報錯。內容控制項、文字方塊等以 raw XML 保存的修訂也處理。
  - 接受：刪掉整列；被刪除的段落標記把內容接到下一段；`rPrChange`、`pPrChange`、`trPrChange`、`tblPrChange`、`tcPrChange`、`sectPrChange`、`tblGridChange` 拿掉。拒絕：刪掉插入的列，拿掉刪除的標記；表格與分節的舊格式還不能恢復，會回報。
  - 標準沒有規定、也還沒量過 Word 的情形不動它並回報：格式不同的兩段要合併、被刪的段落標記後面沒有段落、被刪的列是垂直合併的開頭、儲存格的插入與刪除。
  - **行為改變**：有剩下的修訂時，`tryAcceptAllRevisions()`／`tryRejectAllRevisions()` 以 `RevisionError.partialFailure` 列出它們的 id。
  - 儲存格的 `cellIns`、`cellDel`、`cellMerge`、`tcPrChange` 在表格重寫後仍在；以前會不見。
- **拒絕插入的段落標記時，帶同一個 id 的每一段都處理**（#231）。
- **`insertTextAsRevision` 插入的文字沿用插入點的格式**（PsychQuant/che-word-mcp#296）— 用左邊那個字的格式；在段首用右邊那個字的；段落沒有文字時用段落標記的。修訂標記不複製。以前沒有格式，顯示成文件預設的字型、大小與顏色。
- **tree-backed 讀法（`wireTreeBackedViews: true`）下，接受與拒絕修訂和預設讀法的結果相同** — 以前全部接受／全部拒絕跳過還連著樹節點的表格，段落標記與超連結裡的變更沒有處理，段落也接不到下一段；這些都列在 `partialFailure` 裡。沒有變更的區塊仍然連著樹節點。
  - 樹節點已被直接改過的區塊由節點存檔，所以 `acceptRevision`／`rejectRevision` 拒絕處理裡面的修訂，清單不變。以前回報成功，存檔後修訂還在。全部接受也不再把這種區塊改寫成只有文字。
- **拒絕儲存格裡插入的段落標記時，文字不會越過巢狀表格接到後面的段落** — `rejectRevision` 以前只看下一個段落，`甲, 表格, 乙` 變成甲的文字與乙合併，次序改變。現在和全部拒絕一樣：緊接在後的不是段落時拒絕，文件不變。
- **刪除引用之後，同一個 run 剩下的內容維持原來的次序**（#245、PsychQuant/che-word-mcp#297）— 以前會退回「圖、文字、其他元素」的次序，tab 與換行跑到文字後面。
  - reader 不能解析的圖（例如沒有 `wp:extent`）存檔時照來源寫回，`deleteImage` 卻沒有移除它，存檔後指向不存在的關係。現在一起移除。先編輯同一段、再刪群組裡的圖，也和沒有編輯時一樣拒絕。
  - 內容只有被刪引用的修訂，以及被刪的頁首、頁尾、腳註、尾註裡的修訂，不再留在修訂清單裡。
- **`<w:keepNext w:val="0"/>`、`<w:keepLines w:val="0"/>`、`<w:pageBreakBefore w:val="0"/>` 讀成關閉** — 以前只看元素在不在，讀成開啟，編輯那一段之後也寫成開啟。現在依 ST_OnOff 讀，明確的關閉照原樣寫回，因為它用來取消樣式的設定；之後把屬性設為 `true` 時取代它。
  - 帶有 typed model 沒有的段落屬性的段落，append 到讀進來的文件時不再遺失這些屬性。
  - 表格列的 `cantSplit`、`tblHeader`、`hidden` 也依 ST_OnOff 讀。
  - **行為改變**：這些值的 `keepNext`、`keepLines`、`pageBreakBefore`、`cantSplit`、`isHeader`、`hidden` 是 `false`，以前是 `true`。
- **欄位指令裡的 `<`、`>`、`&` 寫成跳脫字元** — `FieldCode.toFieldXML()` 以前照原樣寫進 `<w:instrText>`，帶 `<`、`<=`、`<>` 的 IF 欄位或含 `&` 的文字讓 `word/document.xml` 無法解析。`fieldInstruction` 是純文字，呼叫端不要先跳脫。
  - **行為改變**：`FieldParser` 回傳的 `instrText` 也是純文字，`&lt;` 還原成 `<`。以前回傳 XML 裡的寫法，所以檔案裡的 IF 欄位比較符號讀不出來。
- **合併儲存格的範圍不成立時擲出錯誤，不再讓程序中止** — `mergeCellsHorizontal`／`mergeCellsVertical` 的結尾等於開頭，或 `mergeCellsVertical` 的欄是負數時，以前會 trap。
  - **行為改變**：垂直合併的範圍裡有一列沒有那一欄時擲出 `invalidIndex`，表格不變；以前只標記其他列。
- **編輯一段時，圖照來源寫回** — model 放不下的圖以前在那一段重寫時遺失：沒有 `wp:extent` 的圖、圖表與文字方塊整個不見，群組只剩第一張圖，單張圖失去裁切、效果、`docPr` 編號與文繞圖距離。現在 `drawing` 的值沒有被改過，就用讀到的 XML。
  - 不能解析成一張圖的 `<w:drawing>`，以及同一個 run 的第二個 `<w:drawing>`，現在在 `Run.rawElements` 裡。
  - 文字方塊裡的文字計入保留空白的序號，後面的 run 不再拿錯空白。
  - **行為改變**：圖屬於群組或文字方塊時，`updateImage` 與 `setImageStyle` 拒絕，文件不變；以前整個群組換成那一張圖。單張圖改大小或樣式時仍由 model 重寫，裁切與效果照舊遺失。

## [3.22.0] - 2026-11-10

### Fixed

- **表格儲存格裡的段落與巢狀表格，重寫成 XML 時維持來源順序**（#248）。預設讀法下編輯表格的任何一格，整張表格都會由 typed model 重寫；`TableCell` 把段落與巢狀表格分存兩個陣列、不記相對順序，輸出時固定先寫全部段落、再寫全部巢狀表格，所以同一張表格裡其他含巢狀表格的儲存格，內容會被搬動：`A, 表格, B, C` 變成 `A, B, C, 表格, 空段`。
  - reader 現在依文件順序單次走訪儲存格的子元素，並記下每個 block 的種類（段落或表格）。writer 在紀錄仍對得上目前的段落數與表格數時，依紀錄的順序輸出。tree-backed 的儲存格直接從節點讀順序。
  - 紀錄只有種類、沒有值，也不參與 `==`。就地改一個段落不影響它。段落陣列或巢狀表格陣列的長度一改變，紀錄就在那一次寫入作廢，之後退回原本的形狀（全部段落、全部表格、結尾補一段）；先減一段再加一段、數量湊回原樣，也不會讓紀錄復活。呼叫端自己建的儲存格沒有紀錄，行為不變。
  - 分不出來的一種寫入：把整個段落陣列換成另一個**等長**的陣列。這和就地改段落是同一種寫入，新段落會放進原本各自的位置。
  - **行為改變**：對一個**以巢狀表格開頭**的儲存格（來源是 `表格, 空段`）呼叫 `updateCell`，文字現在留在表格後面那個段落（`表格, X`）。以前輸出是 `X, 表格, 空段`：`updateCell` 改寫的是儲存格的第一個段落，也就是表格後面那一個，舊的輸出邏輯再把它搬到表格前面、另補一個空段。在 Word 裡對這種儲存格打字，文字也是落在表格後面。
  - 順帶的變化：儲存格裡的段落與巢狀表格改成依文件順序解析，所以兩個**不同種類**的 revision 共用同一個 id 時（Word 不會寫出這種檔案），保留原 id 的是文件順序在前的那一個，另一個拿到新 id。以前巢狀表格後面的段落會先於表格內容被解析。
  - `<w:tc>` 仍然一定以段落結尾：最後一個輸出的不是段落時才補一個，下次讀檔會把它記進順序，不會每存一次多一段（#155）。
  - 量測（合成文件，讀檔 → `updateCell` 改同一張表格的另一格 → 存檔，重複三代）：七種形狀都與來源相同；修正前有四種被搬動。
  - 附帶改善：巢狀表格裡帶 `xml:space="preserve"` 的純空白 `w:t`，在該儲存格的表格後面還有文字段落時不再變成空字串（#133 Measurement 的形態 2b）。原因是舊的兩段式讀法讓空白 overlay 的序號錯位。把 #133 的 8 個形態夾具放進被編輯的表格：修正前 8 個都遺失內容，現在是 6 個（形態 1、2a、4、5，見 #249）。
  - 儲存格裡讀不進 typed model 的子元素（例如區塊層 `w:sdt`）被略過時，現在會把其中的 `w:t` 計入空白 overlay 的序號。以前不計。這個序號是整個 part 共用的，所以錯位的不只是那一格：這個 SDT 之後、整份 `document.xml` 裡的保留空白都會對到錯的序號，包括表格後面的正文段落；純空白的 `w:t` 可能變成空字串，也可能被搬進相鄰的空 run。讀檔當下就會發生，不需要編輯或存檔。SDT 本身的內容在 typed 重寫時仍然不會寫回（#45）。
    - 還沒有涵蓋的：包住整列（`w:tr`）或整格（`w:tc`）的 SDT 在 `parseTable`、`parseTableRow` 被略過時仍然不計數，同樣會讓之後的空白錯位（#249）。
  - tree-backed、只有一張巢狀表格的儲存格，輸出從 `空段, 表格, 空段` 變成 `表格, 空段`。
  - #153、#195 的堆疊深度安排維持：段落的解析與輸出都留在 `@inline(never)` helper，遞迴進巢狀表格的 frame 不放 `Paragraph` 大小的區域變數；`maxSerializationDepth` 的上限照舊。五層巢狀表格在 debug build 的最小安全堆疊：讀檔 180KB（修正前 244KB），`updateCell` 後存檔 148KB（修正前 196KB）。
  - 範圍：保留的是輸出 XML 時的順序。`TableCell.getText()` 只取段落文字，不含巢狀表格；其他走訪儲存格的地方（文字搜尋、欄位更新等）仍然是先全部段落、再巢狀表格。
  - 已知限制：
    - 對某個儲存格加減段落或巢狀表格（`insertParagraph` 進儲存格、`insertNestedTable`、拒絕一個插入的段落標記）之後，那一格退回原本的形狀，這時仍會重排。
    - 把同一個 block 移除再放回去也算：數量回到原樣，但紀錄已作廢，儲存格的 typed 輸出和讀檔時不同。即使之後編輯的是表格以外的地方，#133 的 surgery 也不再沿用這張表格的原 bytes，內容會被重排。以前這個操作序列會保留原 bytes。
    - 儲存格裡的區塊層 SDT、bookmark 標記仍沒有 typed 表示（#45）。

- **live tree 自讀檔後沒被動過時，typed-dirty 的存檔只重寫改過的 body 區塊，沒被碰的區塊沿用原本的 bytes**（#133；維護者 2026-11-09 決定採 (B) tree 層手術）。過去任何會 `markTypedDirty("word/document.xml")` 的操作（`insertParagraph(at:)`、`updateParagraph`、`deleteParagraph`、`insertTable`、`replaceText`、`setPageSize` 等 83 處）都讓 `DocxWriter` 以 typed model 整份重寫 `document.xml`。typed model 從讀檔起就缺了幾種形態（文字方塊 run 裡的公式、純空白的 `w:t`、儲存格裡巢狀表格之後的段落順序、段落層 `w:pPr/w:sectPr`、`w:gridCol`、`w:hideMark`、核取方塊的 `w:sdtPr` 狀態等），所以一次編輯會連帶損壞沒人碰過的段落與表格。
  - 做法：`DocxReader`（預設讀法）讀檔時，在每個 body 區塊的值上蓋一個來源記號，記錄是哪一次讀檔、第幾個區塊。記號不參與 `==`，複製該值時會一起帶走。reader 同時記下 body 讀進來時的 typed 區塊，以及各區塊對應的 live tree 節點。`DocxWriter` 寫 `document.xml` 時，區塊要同時符合兩個條件才照抄原節點的 bytes：一是帶著這次讀檔的記號，而且是唯一帶這個記號、內容沒變的區塊；二是 typed 輸出與讀檔時相同。其餘區塊用 typed 輸出，`sectPr` 也以同樣方式比較。保留的區塊必須維持原本的先後順序，被移動的區塊改用 typed 輸出。body 以外的內容（prolog、root 起始標籤、`w:background` 等）原樣保留。
  - 為什麼要用記號：只比內容的話，分不出 typed 輸出相同、原始 bytes 不同的區塊，例如只差在 typed model 沒建模的分節符。verify 第一輪實測了兩種只比內容時的錯誤：刪掉一個區塊、再把另一段改成相同文字，被刪區塊的分節符會出現在改過的那一段上；刪掉一個普通空段落，旁邊的分節段落也會被重寫。改用記號後，任何不確定的情況都當作「改過」，用 typed 輸出，也就是過去整份重寫時的行為。
  - 判斷「沒變」用 typed 輸出字串而不用 `==`：手寫的 `==` 若漏了某個欄位，也不會把一次編輯誤判成沒變。
  - 重寫的區塊若用到 root 與區塊本身都沒宣告的 namespace prefix，宣告加在該區塊自己的起始標籤上，root 不動。root 已綁定的 prefix 沿用 root 的 URI（Strict 文件的 `w` 仍是 Strict）。區塊自己宣告過的 prefix 不再重複宣告。
  - 被重寫的區塊寫在第一個被刪除或被改寫的來源區塊所在的位置。兩個保留區塊之間只有一個被重寫的區塊時，typed model 看不到的兄弟節點（註解、`w:id` 不是整數的 bookmark）會維持在它後面；有兩個以上時，它們會一起寫在第一個的位置，夾在中間的兄弟節點會移到它們後面。
  - 以下情況退回過去的整份重寫：live tree 在讀檔後被動過（見 Known limits）、讀檔後改過 `documentRootAttributes`、body 層 `sectPr` 不只一個或不在最後、root 底下的 `body` 不是文件中第一個 `body` 元素、重寫的區塊用到沒有已知 URI 的 prefix、任一區塊無法序列化。
  - 量測（同一批真實文件，只記彙總）：
    - body 段落至少 4 個的 78 份文件，做五種操作後存檔：開頭插入一段、刪中段、改中段、刪中段並在尾端加一段、刪第一段並改最後一段。沒被編輯的區塊有元素或文字變少的文件，五種操作都是 0/78。退回整份 typed 重寫時，同一指標在五種操作下都是 40/78，其中 5 份正文有損。
    - 沿用 #133 原本的量測程序（104 份，開頭插入一段後存檔）：正文有損 6 → 0，元素數量變少 53 → 0。
    - 沒有修改的文件經 `writeData` 存檔，`document.xml` 104/104 逐位元組相同。

- **tree-backed 讀法（`wireTreeBackedViews: true`）也套用上面的 surgery，沒被碰的段落不再遺失 `<w:drawing>`**（#129；同一個 Decision (B)）。tree-backed 段落的 typed runs 只有文字（stub），過去任何 typed-dirty 存檔都會把每一段改用 stub 重寫，含圖的段落因此遺失 drawing、rPr、tab、break。現在 reader 在兩種讀法都裝上讀檔基準，存檔時沒被碰的區塊沿用原 bytes。
  - tree-backed 的值和快照共用同一批 `XmlNode`，存檔時快照的序列化反映的是現在的 tree。surgery 原有的檢查已經涵蓋這一點：會寫進輸出的 `XmlNode` 欄位（名稱、屬性、子節點、文字）一改就標 dirty（`didSet`），沒有任何程式會清掉這個標記。dirty 不會往上傳到祖先節點，所以 surgery 遞迴掃描整棵 tree，只要有任何 dirty 節點就退回整份重寫（`testAnEditedTextNodeInsideAParagraphIsNeverOverwritten`；拿掉這個掃描，它就會失敗）。
  - 量測（同一批真實文件，只記彙總；以 tree-backed 讀法讀檔）：78 份文件做 #133 的五種操作，沒被編輯的區塊有元素或文字變少的文件都是 0/78；退回整份 typed 重寫時是 78/78（正文有損 24～25 份）。其中 19 份含 drawing：新路徑下 drawing 變少的文件是 0/19，只有「刪第一段並改最後一段」是 1/19；整份重寫時是 18/19。注意「改」在 tree-backed 讀法下多半沒有生效（#244）：「改中段」78 份都沒有生效；「刪第一段並改最後一段」的修改只在 16 份生效，推測是 #242 的誤綁讓那一段成了一般段落。那 1/19 就是其中一份，drawing 在被改寫的段落裡。沒有修改的文件經 `writeData` 存檔，`document.xml` 78/78 逐位元組相同。
  - `Issue175R2WhitelistInspectorTests` 的 strict `XCTExpectFailure` guard 改成一般斷言，並改名為 `testTreeBackedTypedDirtyKeepsExistingDrawing`。

### Changed

- 上面的修正帶來的可觀察變化：
  - typed-dirty 存檔時，沒被編輯的區塊與 body 以外的內容現在逐位元組保留，不再被 typed 輸出正規化。例如沒被編輯的 run 上 `<w:i w:val="false"/>` 不再被寫成 `w:val="0"`（`RunPropertyOnOffTests` 改成預期原始寫法，另外新增一個編輯該段、仍寫成 `"0"` 的測試）。
  - 沒被編輯的區塊現在保留 typed model 看不到的內容，例如文字方塊與 `m:oMath` 裡的文字。過去整份重寫會順帶把它們丟掉，現在不會。用 typed `replaceText` 做遮蔽時，取代範圍仍只涵蓋 typed model 看得到的文字，這兩處的原文會留在存檔裡。
  - `writeData` 對沒有修改的文件，輸出的 `document.xml` 與來源逐位元組相同；過去會經過 typed 整份重寫。
  - 來源沒有 body 層 `sectPr`、也沒有改過頁面設定時，不再自動補上一個預設的 `sectPr`。
  - reader 把共用同一個 id 的不同種類修訂分開編號（3.20.0），但沒被編輯的段落在存檔時保留來源的 id；typed model 裡仍是分開的 id，新配的修訂 id 也照舊避開檔案中所有 id。存檔後重讀，reader 會再次把它們分開，兩個修訂都能定址（`testAnUntouchedParagraphKeepsItsSourceRevisionIdsAcrossASave`）。`Issue275TrackedParagraphInsertionTests` 中另外兩個測試要檢查 typed writer 的輸出，所以改成先清掉讀檔基準再存檔。

### Known limits

- 被編輯的那一個區塊仍走 typed 輸出，區塊內 typed model 沒建模的內容（例如段落層 `w:pPr/w:sectPr`）仍會遺失。單位是 body 層的區塊：改表格裡的一格，整張表格都會重寫。
- 同一個 session 裡，只要先做過動到 live tree 的操作，之後的 typed 編輯就全部退回整份重寫，#133 的損失會再出現。這類操作包括：在讀進來的文件上 `appendParagraph`（走 op-log 或 #132 的 graft）、op-log 編輯、`applyFormattingProfile`、`materializeTypedTrees`。讀檔時記下的基準不會跟著 tree 更新（#241）。先做 typed 編輯、再 append 時，append 走 op-log 並經過 `materializeTypedTrees`，物化出來的 tree 帶著 surgery 的輸出，所以 append 之後立刻存檔仍會保留；但 append 之後再做任何 typed 編輯，就會退回整份重寫。
- 保留的區塊必須維持來源順序。區塊被移動後（刪掉後在別處插入同一個值），只保留來源順序最長的那一串；其餘改用 typed 輸出。被重寫的不一定是被移動的那一個：相鄰兩段對調時，恰有一段被重寫，可能是沒被移動的那一段。
- 同一個區塊有兩個沒改過的複本時，分不出哪一個是原本的，兩個都改用 typed 輸出，沒被編輯的原區塊也因此失去 typed model 沒建模的內容。Word 2010 以後產生的檔案，段落通常帶 `w14:paraId`，複製時會保留原 paraId（`withStampedParaId` 只替沒有 paraId 的段落配新的），表格、內容控制項等其他區塊則一律不配新 id，所以複製這些值都屬於這種情況。
- tree-backed 讀法下，被改寫的區塊仍用 typed model 序列化。段落的 runs 是 text-only stub，該段的 drawing、rPr、tab、break 會遺失；tree-backed 表格的儲存格段落同樣是 stub，改到表格就整張表用 stub 重寫。被移動的區塊、兩個沒改過的複本，也都屬於被改寫的區塊。修好 stub 本身需要單一節點的 XML 序列化（見 #129 的討論；#106 卡在同一處）。
- tree-backed 讀法下，只要有修改直接寫進 tree（例如 `Paragraph.text` 的 setter），tree 就是 dirty，之後的 typed-dirty 存檔都退回整份重寫。
- tree-backed 讀法下，`updateParagraph` 這類經過 `Paragraph.runs` setter 的修改會被無聲丟掉，與這次的修正無關，舊寫法也一樣（#244）。
- `deleteImage`、`deleteFootnote`、`deleteEndnote`、`deleteComment` 刪掉資源，但沒有移除正文裡的引用（#245）。tree-backed 讀法下，顯示該資源的段落會沿用原 bytes，存檔後可能引用已經不存在的 relationship、腳註、尾註或註解。舊的整份重寫會把所有段落換成 stub，引用是跟著其他內容一起被丟掉的。預設讀法下，typed 重寫本來就會再輸出這些引用。
- 刪掉 pretty-printed body 裡的一個區塊時，它前後的縮排空白會接在一起；區塊本身的 bytes 不變。
- 相關的後續 issue：#241（graft、op-log 之後重新建立基準）、#242（tree-backed 讀法接線的 cursor 錯位；沒被碰的區塊現在依 surgery 自己的配對沿用正確的原 bytes，被編輯的區塊仍受影響）、#244、PsychQuant/che-word-mcp#303（`delete_header` 沒有清掉 `sectPr` 裡的 `w:headerReference`；沒被編輯的段落層 `sectPr` 現在沿用原 bytes，懸空的參照也多了這個來源）。

## [3.21.0] - 2026-11-10

### Added

- **`DocxForm` library product：表單整理，從 macdoc 搬過來**（PsychQuant/ooxml-swift#238）。
  macdoc 的 `word form classify|apply`（PsychQuant/macdoc#249、macdoc#250、macdoc#252、macdoc#253）背後的函式庫，
  過去是 macdoc 套件內的 target，只有 macdoc 用得到；搬過來之後 che-word-mcp 也能依賴它
  （PsychQuant/che-word-mcp#300）。行為不變：
  - 只以字串修改 `word/document.xml` 裡被點名的元素，其他 part 逐位元組照抄；只依賴 ZIPFoundation，
    不依賴 `OOXMLSwift`，所以表單不會經過 typed model 重新序列化。
  - 9 個原始碼檔與 241 個測試從 macdoc `41b6ef38` 逐字搬入。只有兩處不同：註解裡的 issue 編號改寫成
    `macdoc#N`（在這個 repo，`#250` 指的是另一張 issue）；`FormOperations.swift` 的刪除與截斷那一段
    原封不動移到 `FormDeletion.swift`，因為原檔已到 800 行上限。
  - `ApplyOption` 與 `ParagraphKind.applyOption` 沒有搬過來。它們是段落類型對 macdoc CLI 旗標
    （`--field`、`--tick-list`）的對照，只有 macdoc 的 CLI 用，改在 PsychQuant/macdoc#274 移進 MacDocCLI。
  - 新的 `DocxFormPublicAPITests` target 不用 `@testable` 匯入 DocxForm，所以呼叫端用到的符號不再是
    `public` 時，它會編譯失敗。
  - `FormError` 的訊息仍提到 macdoc CLI 的旗標（例如 `--remove-table`），因為 macdoc 的 CLI 測試比對
    這些訊息；MCP 那一面要怎麼呈現，留給 PsychQuant/che-word-mcp#300。同樣沿用 macdoc 的還有兩處：
    `rewriteDocument` 在輸出檔旁建立的暫存目錄仍叫 `.macdoc-form-<UUID>`（寫入中途被中止時會留下），
    `rewriteDocument` 也沒有參數可以調低 512 MB 的讀取上限（`read` 與 `readParts` 有）。

### Changed

- **ZIPFoundation 下限由 0.9.0 改成 0.9.20**（PsychQuant/ooxml-swift#238）。`OOXMLSwift` 與 `DocxForm`
  都用會拋錯的 `Archive(url:accessMode:)`，它在 ZIPFoundation 0.9.17 才加入，所以 0.9.0 到 0.9.16
  本來就編譯不過，只是 SwiftPM 一律解到最新版，平常碰不到。0.9.20 是實際解析並測過的版本。

## [3.20.0] - 2026-11-08

### Added

- **`OOXMLEdit.insertParagraph` 與 `insertParagraphBefore` 可沿用錨點的格式**
  （PsychQuant/ooxml-swift#234，供 PsychQuant/macdoc#251 的 `docx apply` 使用）。兩個 case 多了
  `inheritAnchorFormat: Bool = false`；設為 `true` 時，新段落在 reducer 套用時取錨點的格式，規則與
  macdoc `word form apply --insert-after`（PsychQuant/macdoc#249）一致：
  - 段落格式：複製錨點自己的 `w:pPr`，去掉 `w:numPr`、`w:sectPr`、`w:pPrChange`、`w:pageBreakBefore`；
    段落標記的 `w:rPr` 再去掉 `w:ins`／`w:del`／`w:moveFrom`／`w:moveTo`／`w:rPrChange`。清完沒有子元素
    就不輸出。
  - 文字格式：錨點第一個有文字的 run（最近的外層 `w:p` 就是錨點、直接的 `w:t` 有文字；文字方塊裡的
    段落不算，hyperlink 內的 run 算）的 `w:rPr`，去掉 `w:rPrChange`。元素名稱只認 WordprocessingML
    命名空間：行內數學的 `m:r`／`m:t`／`m:rPr` 不算 run，不會被複製進 `w:r`。
  - 分節符：插在錨點之後、錨點帶 `w:sectPr` 時，`w:sectPr` 從錨點移到新段落，新內容留在錨點那一節；
    插在之前不複製也不移動。
  - 有給 `styleId` 時取代複製來的 `w:pStyle`。
  - 錨點不是 `<w:p>`、payload 另外指定了段落欄位（對齊、間距、縮排、編號、段落標記 rPr、rsid、textId）、
    或 `appendParagraph` 帶這個旗標（它沒有錨點）時，reducer 丟 `malformedOp`，不靜默忽略。
  - 經 op-log 寫進樹，不把 `word/document.xml` 標成 typed-dirty（不走 #133 的 typed 重序列化）。
  - undo：撤銷這次插入時 `w:sectPr` 會回到錨點（undo 是略過被撤銷的 entry 重播）。與其他結構性 op
    一樣，插入要包在 `batchBegin`…`batchEnd` 裡才能 undo；reducer 只單獨 undo `setText` 與
    `setParagraphStyle`。
  - 帶旗標的 `appendParagraph` 匯出成腳本時走 `// @op` 逃生路徑，旗標不會在 DSL 拼寫裡被丟掉。
  複製出來的元素不沿用錨點的 `libraryUUID`。`ParagraphPayload` 新增 optional 欄位 `inheritAnchorFormat`；
  為 `nil` 時不寫進 JSONL，既有 log 的位元組不變、舊 log 照常解碼。

- **`insertParagraphAsRevision(_:at:author:date:)`：以追蹤修訂插入段落**（PsychQuant/che-word-mcp#275）。
  過去沒有任何追蹤式的段落插入：`insertParagraph(_:at:)` 照原樣插入，所以在修訂模式下為
  別人的稿子加一段，讀起來像是原作者寫的。Word 對插入的段落記兩次——run 外的 `<w:ins>`，
  以及段落記號上的 `<w:pPr><w:rPr><w:ins …/></w:rPr></w:pPr>`；模型過去沒有欄位表達後者。
  新 API 對兩者使用同一個修訂 id，支援所有 `InsertLocation`，修訂模式關閉時丟出
  `trackChangesNotEnabled`（未追蹤的插入仍走原本的 `insertParagraph(_:at:)`，行為不變）。
  附加到最後（`.paragraphIndex(body.children.count)`）走 `appendParagraph` 的 graft 路徑，
  文件其他部分不會從 typed model 重新序列化（那會丟掉中段分節符號等，見 #228）。
  段落含有超連結、欄位、alternate content 或 content control 時拒絕（這些內容帶不了
  修訂 id，插進去會變成追蹤段落裡的未追蹤內容）。
- **`Paragraph.markRevisionId`**：段落記號的插入修訂，輸出為段落記號 `<w:rPr>` 的第一個
  子元素（CT_ParaRPr 的 track-change 群組在 EG_RPrBase 之前），段落沒有段落記號格式時一併建立
  `<w:rPr>`。讀檔時 `DocxReader` 也把段落記號上的 `<w:ins>` 讀成這個欄位（Word 給它獨立的
  id，che-word-mcp 寫的與 run 共用），並移除 raw 副本，存檔時只寫一次；刪除或搬移的段落記號
  仍保留為 raw。

### Fixed

- **測試 fixture 的數值字元參照還原成原本的寫法；本機 `swift test` 重新全綠**（#222）。
  2026-09 底改寫 3.19.0 以前的 git 歷史、依 issue 搬遷重新編號 `#數字` 時，替換也套進了
  XML 數值字元參照：`&#57;`（`9`）變成 `&#211;`，`&#62;`（`>`）變成 `&#214;`，`&#65;`
  變成 `&#217;`，`&#66;`（`B`）變成 `&#218;`，`&#000000000000000000000054;` 的前導零也被
  吃掉。fixture 改為解碼成 `rIdÓ`、`AÚ`，預期值仍是 `rId9`、`AB`，所以
  `Issue137to139InspectorParserTests` 與 `RawChannelSlotTests` 有 7 個斷言失敗；平台 parser
  與 library 程式碼都沒有問題。3.11.0 以前寫的部分，照改寫前的 3.11.0 內容逐處還原；
  3.11.0 以後寫的部分本機沒有改寫前的版本，依上下文還原：`rId9` 的預期值，以及 #148
  重現步驟裡 `Target="a/&gt;b.xml"` 的讀法。這部分包括 `DocxWriter` 與 `RelationshipsOverlay`
  的註解、本檔兩處，以及 `Issue83_…_WriterRelsTests` 的兩個 fixture。這兩個 WriterRels 測試
  被改壞後照樣通過：一個只檢查拒絕訊息指名 `#142`，一個只比對三次存檔的位元組相同。所以
  兩個測試現在都多了一個斷言，確認 fixture 解碼後是預期的值；其他測試的 fixture 被改壞時，
  會以原本的斷言失敗的形式出現，而不會指名 fixture。CI 只編譯、不執行測試，所以這類損壞
  在 CI 上看不出來，另見 #235。
- **`acceptRevision`／`rejectRevision` 依修訂 id 找目標，不再依記錄下來的段落索引與文字比對**
  （PsychQuant/che-word-mcp#280，併入 #275）。過去兩者用 `Revision.paragraphIndex` 找段落——
  只在建立時記一次、之後插入或刪除段落就過時，`insertTextAsRevision`／`deleteTextAsRevision`
  甚至一律記成 0——再用修訂的文字快照對該段每個 run 做 `replacingOccurrences`。結果：在修訂
  上方插一段之後，接受或拒絕會作用在別的段落；接受「刪除 the」會刪掉同段所有的 "the"；
  拒絕一個多 run 的插入段落時，文字會沒有修訂標記地併進下一段。現在掃描修訂所屬 part 中
  帶有該 id 的段落（run 的插入／刪除／搬移與格式修訂、段落記號、段落格式修訂、段落的修訂
  清單）。退回原本的索引與文字比對只發生在不是讀檔、也不是產生器建立的修訂上（直接透過公開
  model 建立，即使帶有標記）。讀進來或產生器建立的修訂若已沒有任何段落帶著它（例如段落被
  `deleteParagraph` 刪掉），視為孤兒：只移除這筆記錄，不動任何文字；包著超連結等內容、以 raw
  XML 保存的修訂也一樣。`Revision` 以不參與 `==` 的 `isAnchored` 記錄這個差別。
- **讀檔時，不同種類的修訂共用同一個 id 會被重新編號**（che-word-mcp#275 verify round 3）。run 只帶
  修訂 id、不帶型別，所以兩筆不同型別的修訂共用一個 id 時，所有只看 id 的查找（寫回時的修訂包裝、
  段落內的 accept／reject、文件層的修訂清單）都會解析到先出現的那一筆：與段落記號插入共用 id 的
  run 刪除，存檔後變成包著 `<w:delText>` 的 `<w:ins>`，一次 accept 或 reject 也同時作用在兩筆上。
  Word 不會寫出這種檔案，其他工具與刻意構造的檔案會。現在讀檔時每筆修訂依種類登記它的 id，後出現、
  種類不同的那筆改用新的 id（包著超連結等內容、以 raw XML 保存的修訂，新 id 也寫進它的 raw XML）；
  同種類共用 id 仍視為同一筆修訂（che-word-mcp 寫的段落記號與其 run、被標記切開的同一筆刪除）。
  新 id 避開檔案中所有修訂 id。
- **`allocateRevisionId()` 避開只以 raw XML 保存的修訂 id**（刪除或搬移的段落記號、表格列的修訂
  等）：讀檔時記在不參與 `==` 的 `RevisionsCollection.reservedIds`。過去新修訂可能拿到與它們相同的
  id。移除沒有呼叫者的 `RevisionsCollection.nextRevisionId()`。
- **拒絕段落記號插入時不再刪除未追蹤的內容，也不會悄悄變成接受**。Word 自己的 `_GoBack` 書籤
  與拼字標記不算內容，直接捨棄；段落裡還有其他非 run 內容（書籤、註解範圍——含本 session 以
  `insertComment` 加的——超連結、欄位、content control、註腳參照等）時，Word 會把它們併進下一段，
  這還不支援，所以拒絕會在改動任何東西之前丟出 `RevisionError.cannotReject`。只剩 run 時才併進
  下一段，併入的 run 帶著它們所屬修訂的定義，並排在下一段原有內容之前（模型與存檔順序一致）。
  header／footer／註腳中的段落記號照同一套規則處理（該 part 至少保留一段）。讀進來的段落記號
  修訂排在該段修訂清單最前面，`tryRejectAllRevisions`（由後往前）因此先處理內容、最後處理記號。
  移除插入的 run 之後段落仍留有文字、卻沒有可併入的下一段時（它是該容器的最後一段，或後面接著
  表格、content control）——例如在表格前的段落中間按 Enter——拒絕同樣丟出 `cannotReject`，而不是
  只清掉記號（等於接受）。分頁符號（`hasPageBreak`）也算非 run 內容。
- **段落記號上以 raw 保存的 `<w:del>`／`<w:moveFrom>`／`<w:moveTo>` 緊接在插入記號之後輸出**，
  不再排在格式之後（CT_ParaRPr 的 track-change 群組在 EG_RPrBase 之前）。
- **`insertTextAsRevision`／`deleteTextAsRevision` 拒絕在追蹤修訂內部編輯**：把追蹤插入的段落裡的
  字標成刪除，會把它移出那筆插入，之後拒絕該段落插入時它被併進下一段。巢狀修訂見 che-word-mcp#293。
- **`allocateRevisionId()` 不再因檔案中的極大 id 而 trap**：id 來自檔案，`Int.max` 會讓
  `+ 1` 溢位、整個 MCP server 崩潰。最大 id 超過 `Int.max / 2` 時改用最小的、而且下一個 id 也
  未被使用的正整數（move 會用 id 與 id + 1）。`insertParagraphAsRevision` 內原本的
  `preconditionFailure` 也改為丟出錯誤；`.paragraphIndex` 超出範圍時與 `insertParagraph` 一樣丟出
  錯誤；段落含任何非 run 內容都拒收。
- 新增 `RunProperties.hasDirectFormatting`。
- **`<w:color>` 的 theme 屬性與 `<w:rFonts>` 的 theme 字型，在任何編輯後存檔不再整份文件消失**（PsychQuant/che-word-mcp#274）：
  `DocxReader.parseRunProperties` 過去只讀 `<w:color>` 的 `w:val`，以及 `<w:rFonts>` 的
  `ascii`／`hAnsi`／`eastAsia`／`cs`／`hint`；這兩個元素又列在已辨識的 rPr 子元素集合裡，
  不會被當原文保留到 `rawChildren`。只存檔不改時原檔位元組直接沿用，所以無損；但只要有
  任何編輯讓 writer 從 typed model 重新產生該 part，`w:themeColor`／`w:themeTint`／
  `w:themeShade` 與 `w:asciiTheme`／`w:hAnsiTheme`／`w:eastAsiaTheme`／`w:cstheme` 就從
  **每一個** run、段落記號 rPr 與樣式 rPr 上消失（同一個 parser 由四處共用）；只有 theme
  屬性的 `<w:rFonts>` 會整個元素不見。Word 在內文 run 上大量寫入
  `w:themeColor="text1"` 與 `w:eastAsiaTheme="minorEastAsia"`：實測一份 Word 撰寫的稿件，
  一次 `insert_paragraph` 加存檔讓 `w:themeColor` 從 2225 處掉到 122 處；修正後同一操作是
  2225 → 2221，剩下的 4 處都在 Word 寫入的 `<w:rPrChange>` 裡，那是整個元素被丟掉
  （PsychQuant/che-word-mcp#279），不在本修正範圍。`styles.xml` 的 docDefaults 走另一條
  保存路徑，不受影響。

  現在 `RunProperties` 新增 `themeColor`／`themeTint`／`themeShade`，`RFontsProperties`
  新增 `asciiTheme`／`hAnsiTheme`／`eastAsiaTheme`／`csTheme`（輸出為 `w:cstheme`），讀進、
  寫回；新欄位排在既有屬性之後，沒有 theme 屬性的檔案輸出位元組不變。CT_Color 規定
  `w:val` 必填，所以有 theme 顏色但沒有明確值時（只帶 theme 的 patch，或來源本身漏寫）
  輸出 `w:val="auto"`；這種來源存檔一次後再讀回，`color` 會是 `"auto"` 而不是 nil。
  既沒有 `color` 也沒有 `themeColor` 的 tint／shade 不套用到任何東西，不輸出。`appendParagraph` 的 op-log 路徑把 `RunPayload` 有的三個 theme 字型
  帶過去；帶有 theme 顏色或 `w:cstheme` 的 run 不走 op-log（`RunPayload` 沒有對應欄位，
  過去在這裡也會被丟掉），改為嫁接進 live tree、不行再退回 typed 路徑。和既有帶
  `lang`／`rStyle` 等屬性的 run 一樣，這種 append 之後 undo／redo 沒有 replay base。

  連帶影響：編輯過的 Word 文件現在保留 `w:themeColor` 與 `w:cstheme`，而
  `ReverseExtractor` 目前不處理這兩個屬性，所以這類段落會改走 raw channel，
  che-word-mcp `export_script`／`get_script_coverage` 的覆蓋率數字會比過去低。這是回到與
  未編輯原檔一致的結果（原檔本來就有這些屬性），不是正確性退化。

### Changed

- **Source 相容性：對 `OOXMLEdit.insertParagraph`／`insertParagraphBefore` 做位置式 pattern match 要多一格**
  （#234）。建構（`.insertParagraph(after:content:styleId:)`）照樣編譯；但 `case .insertParagraph(let a, let c, let s)`
  與 `case .insertParagraph(_, let c, _)` 這類 tuple pattern 要補第四個位置（`let inherit` 或 `_`）。

- **直接指定 `RunProperties.color` 會清掉 theme 顏色三欄；指定 `RFontsProperties` 某一軸的
  具名字型會清掉該軸的 theme 字型**（PsychQuant/che-word-mcp#274）。Word 讓 theme 屬性
  優先於 `w:val` 與同一軸的具名字型（ECMA-376 §17.3.2.6、§17.3.2.26）。這個版本開始讀進
  theme 屬性之後，若不清除，任何「複製既有 rPr 再改一個欄位」的呼叫端在帶 theme 的 run 上
  改色或改字型都不會生效，例如 che-word-mcp 的 `format_text(as_revision: true)`，它把複製來的
  rPr 交給 `applyRunPropertiesAsRevision`，中間不經過 merge。3.19.0 時這些呼叫反而有效，
  因為 theme 屬性根本沒被讀進來。清除寫在屬性的 `didSet`，`init` 不會觸發；要同時設定
  兩者時，先設 `color` 或具名字型，再設 theme 屬性，順序反過來 theme 會被清掉。
  同理，指定 `themeColor` 會清掉 `themeTint`／`themeShade`（它們修飾的是舊的 theme 顏色）。
- **`RunProperties.merge(with:)` 的顏色規則**（PsychQuant/che-word-mcp#274）：patch 帶
  `color` 時，theme 顏色三欄清掉（同上）；帶 `themeColor` 時，三欄整組換成 patch 的值，
  舊的 tint／shade 屬於舊的 theme 顏色，一併換掉，`color` 保留作 `w:val` 的 fallback；
  只帶 `themeTint`／`themeShade` 時，若已有 theme 顏色就只調整這兩欄，沒有就不做事。不碰顏色的
  patch 不受影響。tree／op-log 路徑的改色目前仍只改 `w:val`（既有行為，見 #225）。

## [3.19.0] - 2026-09-28

### Changed

- **`Table(rowCount:columnCount:)` 建立的空白表格，記憶體用量大幅降低（#180）**：
  che-word-mcp#234 實測 65536×63 的空白表格建立後常駐約 9.0 GB、存檔峰值 14.2 GB，平均每個
  空白儲存格約 2.2 KB——即使該表格存出來只有 0.8 MB。量測 `MemoryLayout` 找到根因：
  `Paragraph` 的 stride 高達 4128 bytes，其中 `ParagraphProperties`（1944 bytes）被內嵌了
  **兩次**——一次是一定會用到的 `properties` 欄位，一次是幾乎永遠是 `nil` 的
  `previousProperties: ParagraphProperties?`（Swift 對 struct 的 `Optional` 即使是 `nil`
  仍保留完整大小的空間）。加上 `TableCell.init()`／`Table.init(rowCount:columnCount:)`
  每個儲存格、每一列都重新配置一份全新陣列，即使內容完全相同。

  三處修正（皆為儲存層優化，不改變任何公開型別、輸出位元組不變）：
  1. `Paragraph.previousProperties` 改為透過內部 reference type 間接儲存（boxed），`nil`
     時只佔 8 bytes 而非 1944 bytes，`Paragraph` 的 stride 因此降到 2192 bytes——這對所有
     段落都有效，不限空白儲存格。
  2. `TableCell.init()` 改用共用的靜態預設段落陣列，同一份空白儲存格的段落陣列在多個儲存格
     間透過 Array 的 copy-on-write 共用，直到真的被個別修改才各自複製。
  3. `Table.init(rowCount:columnCount:)` 只建立一列的空白儲存格陣列，所有列共用同一份
     （同樣透過 copy-on-write），不再每列各自配置。

  實測（debug build，20000 列 × 10 欄 = 20 萬格）：建立表格的常駐記憶體增量從約
  5895 bytes/格降到約 5 bytes/格。序列化輸出、個別儲存格修改後的正確性（copy-on-write
  不會外漏到其他儲存格／列）均有測試涵蓋。

- **`insertBulletList`／`insertNumberedList` 批次建立清單從 O(N²) 改為攤銷線性（#88）**：
  每插入一個段落都會呼叫 `withStampedParaId`，而它每次都對整份文件重新掃描一次
  （`getAllParagraphs()`，遞迴走訪 body、所有表格儲存格、所有 content control）以取得
  現有 `w14:paraId` 集合，藉此配發不重複的新 id。清單類 API 逐項呼叫這個函式，插入 M 個
  項目到已有 N 個段落的文件，成本是 O(M×(N+M))——M 主導時等同 O(M²)。新增
  `withStampedParaIds`（複數）一次掃描現有 id 集合，再從單一遞增的產生器＋集合為整批
  段落配發 id，`insertBulletList`／`insertNumberedList` 改為呼叫這個批次版本一次，插入
  迴圈內每項的 `withStampedParaId` 因為段落已經有 id 而直接走現有的快速路徑。實測
  （反例：250 項對 1000 項的比值 15.86，接近純二次方的 16；修正後同規模比值約 4.2，
  符合線性）：新增/移除 id 的行為、id 唯一性、呼叫端可預先指定 id 的既有約定皆不變，
  純屬效能修正。

### Fixed

- **跨文件 OMath splice（`spliceOMath`／`spliceParagraphOMath`）的 `rPrMode`（`.full`／
  `.omathOnly`／`.discard`）過去只影響記憶體中的 `Run.properties`，實際存檔時完全不會
  出現**（#117）。根因是新建的公式 Run 用 `Run.rawXML` 承載複製過來的 OMath 內容，而
  `Run.toXML()` 對 `rawXML` 的處理是「整個 `<w:r>` 直接原樣輸出」，會在跑到 `<w:rPr>`
  的輸出程式碼之前就整個函式提前 return，因此不管 `rPrMode` 選哪一種，複製過去的字型、
  大小、語言、粗體/斜體設定實際存檔後全部消失。現在改用 `Run.rawElements`（現有的
  「原樣保留 Run 子元素」機制）承載公式內容，讓一般的 Run 序列化路徑照常先輸出
  `<w:rPr>`（若非空）再輸出公式本體。這只改變 splice API 自己新建的 Run 如何承載公式，
  不影響 `Run.rawXML` 既有的其他用途（如網域碼、內容控制項）。
- **`spliceOMath`／`spliceParagraphOMath` 的 `.omathOnly` rPr 模式一直沒有複製
  `lang`（語言標籤）**（#117）。spec.md／design.md 對 `.omathOnly`
  白名單的文件從一開始就寫明包含 `rFonts`／`sz`／`lang`／`bold`／`italic`，但實作只
  複製了前後兩組、漏了 `lang`——這個落差比這批 OMath splice 修正本身還早存在，
  這次一併補上，`.omathOnly` 現在會正確複製來源的 `<w:lang>`（`val`／`eastAsia`／
  `bidi` 三軸皆是，逐字複製，因為 `LanguageProperties` 沒有布林欄位，不像
  bold/italic 需要處理「未指定 vs 明確關閉」）。
- **跨文件 OMath splice：`.atStart`／`.atEnd` 不再只看 Run 的位置**（#122）。
  過去計算「插到最前面／最後面」時只看目標段落既有的 Run 位置，忽略段落其餘
  12 種依位置排序的內容（直接子層公式、超連結、書籤等）。兩個實際後果：
  (1) 目標段落若含 API 建立、尚未指定位置的 Run（`position == nil`），
  `.atEnd` 會把新公式插到該 Run **之前**而非之後；(2) 目標段落若含位置較高的
  直接子層公式（例如既有 `<m:oMath>` 在 position 100），`.atEnd` 算出的新
  位置可能小於 100，導致新公式被插到既有公式**之前**。現在 `.atStart`／
  `.atEnd` 一律考量全部 13 種依位置排序的內容決定邊界，且 `.atEnd` 在插入前
  會先把段落內任何「尚未指定位置」的內容依現有輸出順序賦予明確位置，確保新
  公式真的排在最後面（而不是被结构性地插到那些內容前面）。
- **跨文件 OMath splice：直接子層 `oMathPara` 不再被記成 `oMath`**（#124）。
  `spliceOMath`／`spliceParagraphOMath` 把來源段落裡當作 `<w:p>` 直接子元素的公式
  （非包在 Run 裡）複製到目標段落時，過去無論來源根元素是 `<m:oMath>` 還是
  `<m:oMathPara>`，一律把目標的 `unrecognizedChildren` 項目命名為 `"oMath"`，導致
  型別中繼資料與實際承載的 XML 根元素不一致。現在改為沿用來源自己的根元素名稱，
  `oMathPara` splice 後仍是 `oMathPara`。
- **`spliceParagraphOMath`（整段批次 splice）的自動定位在兩種情況會算錯位置**
  （#125）。(1) 來源段落最前面就是公式、前面沒有任何文字時，過去會被當成「找不到
  對應內容」而退化成插在目標段落最後面，而不是插在最前面；(2) 判斷「這個公式對應
  到來源哪個 Run」時是逐位元組比對，但擷取公式時可能會補上原本沒有明講的命名空間
  宣告，導致比對永遠失敗、每個公式都被誤判成「對應不到」，全部退化成插在最後面
  ——公式數量看起來還是對的（所以只檢查數量的測試看不出來），但公式在段落裡的
  相對位置整個錯亂，不再與原文交錯。現在正確區分「對應到來源、但前面沒有文字」
  （正確地插到最前面）與「真的對應不到來源」（丟出明確錯誤，不再猜一個位置），
  且比對命名空間時套用與擷取階段相同的正規化。

- **`DocxReader.read` 在 debug build 讀取巢狀表格文件時可能堆疊溢位當掉（#153）**：
  根因有兩處，皆為 `-Onone` debug build「函式堆疊框大小＝函式內所有區域變數大小總和、
  不隨執行進度縮小」的已知模式（與 #195 的寫入端根因同類）：(1) `read(from:
  wireTreeBackedViews:)` 原本是單一約 830 行函式，headers／footers／footnotes／
  endnotes／core.xml／comments.xml／commentsExtended.xml 等全部依序內嵌在同一函式
  本體，即使文件完全沒有這些可選 part，對應區域變數仍佔用堆疊空間；(2) `parseTable`／
  `parseTableCell` 逐層遞迴時，段落解析迴圈與表格屬性解析區塊的區域變數會跨越遞迴呼叫
  持續留在堆疊上。兩處皆拆成多個 `@inline(never)` 輔助函式，讓區域變數在該階段/該層
  返回後立即釋放。以 512 KB 執行緒（比照 Swift concurrency 協作執行緒池的堆疊大小，
  與 #195 相同量測基準）實測：讀取單一表格（無巢狀、無其他可選 part）所需堆疊由約
  320 KB 降到約 210 KB；讀取到 reader 自身巢狀深度上限（5 層）所需堆疊由約 496 KB
  （在假設的 512 KB 生產環境堆疊下僅餘約 4% 餘裕）降到約 336 KB（餘裕約 34%）。
  純讀取行為不變，只改變其堆疊使用量。

- **巢狀表格超過序列化深度上限時，寫入端改為在寫出任何位元組之前偵測並拒絕，不再靜默略過
  多出的層（#196）**：`#195` 為 `TableCell.toXML(depth:)` 加上的遞迴深度上限
  （`Table.maxSerializationDepth = 10`）超過時只是在迴圈裡 `continue` 跳過多出的巢狀表格，
  存出去的檔案就這樣少了內容，`DocxWriter.write`／`writeData` 卻仍回報成功。現在寫入前會先
  掃描整份文件（body、header／footer、footnote／endnote，含巢狀在 content control 內的表格）
  量測每個表格自身的巢狀深度，只要有任何一個超過上限就直接丟出既有的
  `WordError.nestedTooDeep(depth:max:)`（不新增錯誤型別），不寫入任何位元組、不留下部分寫入
  的檔案或半殘留的目標檔。`toXML(depth:)` 內的截斷防護保留作為最後一道防線（避免萬一繞過此
  掃描時仍可能發生的堆疊溢位），行為不變。只有直接透過公開 API（`TableCell.nestedTables`
  沒有深度檢查的設值器）建構的巢狀表格才可能觸發此錯誤——目前沒有已知的一般使用路徑會踩到，
  `word/comments.xml` 沒有表格序列化的介面，故不在掃描範圍。

- **巢狀內容控制項（`<w:sdt>`）讀取時新增深度上限，補齊與表格深度防護不一致的缺口（#55）**：
  巢狀表格早就有讀取端深度上限（`DocxReader.MAX_TABLE_NEST_DEPTH = 5`），但巢狀
  content control（Word 稱「結構化文件標籤」／內容控制項）完全沒有對應的深度檢查——刻意構造的
  深度巢狀 SDT-in-SDT 文件理論上可以耗盡呼叫堆疊，且沒有任何上限攔截。現在三個獨立的巢狀
  SDT 解析路徑（段落內 SDT、body 層級的區塊 SDT、header／footer／footnote／endnote 容器
  內的區塊 SDT）都套用同一個上限（`SDTParser.MAX_SDT_NEST_DEPTH = 5`，比照表格深度上限的
  數值與理由），超過時丟出既有的 `WordError.invalidDocx`，清楚拒絕而非當機或卡住。一般文件
  的內容控制項巢狀通常只有一兩層，此變更不影響任何正常使用情境。

- **像素轉 EMU 沒有範圍檢查，極端值會讓整個呼叫端行程當掉（#178）**：`Drawing.from`、
  `Drawing.anchorFromPixels`、`WordDocument.updateImage` 換算像素到 EMU（乘以 9525）時，
  像素值大於約 `Int.max / 9525`（約 9.7×10¹⁴）就會觸發整數溢位 trap，直接讓整個宿主行程
  當掉——任何把外部輸入（MCP 參數、CLI 引數、不受信任檔案讀到的值）轉交給這些 API 的呼叫端
  都可能被單一參數打掛。負值與 0 先前也不會被擋下。

  **新增 `Drawing.validated(widthPx:heightPx:imageId:name:)` 與
  `Drawing.anchorValidated(widthPx:heightPx:imageId:position:name:)`**：換算前驗證，非正值或
  換算後超出 `wp:extent/@cx`／`@cy`（`ST_PositiveCoordinate`，0 至 27273042316900）範圍一律
  拋出新的 `ImageError.dimensionOutOfRange`，不當機。`WordDocument.updateImage` 本來就會
  `throws`，直接補上同一套驗證。


### 升級注意

- **`.atEnd` splice 可能改寫目標段落既有內容的 `.position` 欄位**（#122）。若目標
  段落原本就有任何「尚未指定位置」（`position == nil`／`0`，通常是純 API 建立、
  從未經過任何 position-aware 操作的 Run／hyperlink 等）的內容，`.atEnd` 插入前
  會先把這些內容依現有輸出順序賦予遞增的正數位置，讓新公式能真正排在它們後面。
  若呼叫端在 splice 之後直接檢查這些既有內容的 `.position` 欄位，會看到從 `nil`
  變成一個具體正整數；但序列化順序本身不變（只是把原本靠隱含順序決定的東西變成
  顯式數值）。**已知限制**：`Paragraph.footnoteIds`／`endnoteIds`（透過
  `insertFootnote`／`insertEndnote` 設定）不是這 13 種依位置排序的內容之一、沒有
  `position` 欄位可以賦值，`.atEnd` 因此**不保證**排在既有腳註／尾註參照之後——
  詳見 spec.md 對應 Scope note 與實作報告的殘留風險段落。

- **`spliceParagraphOMath` 對「真的對應不到來源 Run」的公式，行為由「靜默插到最後面」
  改為「丟出 `OMathSpliceError.contextAnchorNotFound`」**（#125）。過去這種情況因為
  命名空間比對的缺陷會被誤判成「對應不到」，因此靜默發生、呼叫端從未見過對應的錯誤；
  修正比對邏輯後，這類誤判在絕大多數情況下已經不會再發生（公式能正確對應回來源），
  但若真的遇到公式與 Run 對應失敗的邊界情況，呼叫端現在會收到明確錯誤而非過去那種
  「呼叫成功但公式位置全部跑掉」的結果。

- **`spliceOMath`／`spliceParagraphOMath` 新建的公式 Run，其記憶體內部承載方式改變**
  （#117）。呼叫這兩個 API 後、**存檔重讀之前**，若你的程式直接檢查剛建立的公式 Run，
  過去會讀到 `Run.rawXML` 非 nil；現在 `Run.rawXML` 為 nil，公式改放在
  `Run.rawElements`（`RawElement(name: "oMath" 或 "oMathPara", xml: ...)`）。這只影響
  **存檔前、記憶體內**直接讀 `rawXML` 的程式；一旦呼叫 `DocxWriter.write` 存檔、再用
  `DocxReader.read` 讀回，公式一律回到讀取器慣用的 `Run.rawXML` 表示，與這次修改前後
  完全一致。若你的程式只在存檔重讀後檢查內容（一般用法），這個改變不可見。

- `DocxWriter.write`／`writeData` 遇到巢狀超過 10 層的表格，改為在寫出任何位元組之前丟出 `WordError.nestedTooDeep(depth:max:)`（#196）。過去會靜默略過多出的層並回報成功。讀取端上限是 5 層，只有直接用公開 API 建構超過 10 層結構的呼叫端會遇到。

- 讀入內容控制項（`<w:sdt>`）巢狀超過 5 層的文件，改為丟出 `WordError.invalidDocx`（#55），與表格的讀取深度上限一致。一般文件的內容控制項只有一兩層。

- `Drawing.from`／`Drawing.anchorFromPixels` 標記為 deprecated（#178）：保留原簽名以維持相容，極端值改為截斷到 `Drawing.maxPositiveCoordinateEMU`（非正值截斷為 0）而不再讓行程當掉，但無法回報錯誤；新程式請改用會拋出 `ImageError.dimensionOutOfRange` 的 `Drawing.validated`／`anchorValidated`。函式庫內部的三個 `insertImage` 多載與 `WordDocument.updateImage` 已改用驗證版本，遇到非正值或超出 `ST_PositiveCoordinate` 範圍的尺寸會丟錯。

## [3.18.1] - 2026-09-28

### Security

- **`DocxReader` 讀入 `.docx` 內嵌圖片時不再受路徑穿越攻擊影響**。過去 `word/_rels/document.xml.rels`
  的圖片關係 `Target` 屬性會直接與解壓目錄組成路徑後讀取，沒有任何範圍檢查；只要 `Target` 帶足夠的
  `../`（或以反覆出現的子字串製造出等效的 `../`），讀入端就會把呼叫端主機上、封裝之外的任意檔案內容
  讀進 `document.images`，並可能經由匯出或存檔再寫出。影響範圍是所有讀入不受信任 `.docx` 的呼叫端
  （含 che-word-mcp 的 `export_all_images` 等匯出工具）。
- 圖片關係 `Target` 現在依 OPC（ECMA-376 Part 2 §9.3）規則正確解析：相對路徑以其所屬 `.rels` 對應
  part 的目錄為基準（`word/_rels/document.xml.rels` 的基準是 `word/`），以 `/` 開頭者以封裝根目錄
  為基準（不是檔案系統根）；解析、正規化並解開符號連結後，結果必須落在解壓目錄之內且是一般檔案，
  否則不讀取。`TargetMode="External"` 一律不讀。合法但走訪上層再回到手足目錄的 Target（例如
  `../media/image1.png`）仍可正常解析，不受影響。
- 新增 `WordDocument.imageTargetContainmentFailures`（唯讀公開欄位）：記錄因路徑穿越、
  `TargetMode="External"`、目標為目錄、符號連結逃逸或找不到目標而被拒絕讀取的圖片關係，
  以關係 `Id` 為鍵。讀入本身不會因此中止，只是該圖片不會出現在 `document.images` 中。

## [3.18.0] - 2026-09-28

### Added

- **`SectionProperties` 新增頁面框線（`<w:pgBorders>`）與欄的個別寬度／等寬／分隔線
  （`w:equalWidth`／`w:sep`／`<w:col>`）的讀寫**（#191）。讀入含這些設定的文件後，任何無關
  的 typed 編輯不會再讓它們消失；沒有頁面框線、欄寬相等（schema 預設）的文件輸出不變。

### Fixed

- **表格列（`<w:trPr>`）裡未建模的子元素（條件格式、列前後空欄、列層級儲存格間距覆寫、
  列的追蹤修訂標記）不再被任何 typed 編輯連帶清除**（#184）。這些子元素會原樣保留並依
  ECMA-376 schema 順序與其他列屬性一起輸出。
- **段落與 run 自身的 rsid 屬性（`w:rsidR`／`w:rsidRPr`／`w:rsidRDefault`／`w:rsidP`）不再被
  任何 typed 編輯連帶清除**（#185）。這些屬性是 Word 用於文件比對／合併修訂的識別碼，過去
  一次無關的 typed 編輯就會讓整份文件的段落與 run 幾乎全數遺失這些屬性。
- **表格儲存格底色使用 theme 色（`w:themeFill` 等）時不再被任何 typed 編輯連帶清除**
  （#188）。讀取路徑補上與段落底色相同的六個 theme 屬性。
- **關閉底線現在真的會關閉，不再被樣式的底線透過**（#189）。過去關閉底線（`setUnderline(false)`／`format.underline = false`）會直接移除 `<w:u>`；若段落或字元樣式本身有底線，底線會經由樣式繼承透出來，等於關閉沒有效果。現在改為寫出明確的 `<w:u w:val="none"/>` 覆蓋樣式的底線，與 3.15.0 對 `setBold(false)` 的修法一致。
- **`DocxWriter` 不再把 styles／settings／fontTable／numbering 的關係 id 寫死成
  `rId1`–`rId4`**（#83、#140、#149）。overlay 模式下，這四個固定身分的 part 一律優先沿用
  來源封裝裡「同一個 relationship Type」既有的 id 與 Target（例如 python-docx 或其他工具
  把 styles 編在 `rId9`、fontTable 編在 `rId11`），只有來源沒有該 part 時才配新 id；配新 id
  時會避開文件裡任何既有的 id（包含 headers／footers／images／hyperlinks 與來源封裝其他
  relationship），不再無條件套用歷史上的 `rId1`／`rId2`／`rId3`／`rId4`。三個具體後果：
  來源用非標準 id 編號這四個 part 時，舊版會把它們錯誤地丟棄或與其他 relationship 互換（症狀
  是 `numbering.xml` 憑空消失、或 styles／settings 的 Target 互相對調）；一份合法封裝若把
  `rId1` 用在圖片，舊版一律拒絕存檔（`WordError.invalidDocx` 具名指向 #140），現在能正常存檔；
  依「先插入圖片、再建立編號定義」的一般操作順序，圖片與 numbering 的固定插槽在寫出時
  搶用同一個 id 導致存檔失敗，現在也已排除。這四個 part 本來就只靠 relationship Type
  被 Word 找到（`word/document.xml` 內文從不用 id 參照它們），改變它們的 id 不影響其他任何
  部分。真實 Word 產生的文件本來就把這四個 part 編在 `rId1`–`rId4`，沿用來源 id 的規則對它們
  是恆等變換，既有的 byte-equal round-trip 測試輸出不受影響。
- **`hasNewTypedRelationships`（決定是否要重寫 `word/_rels/document.xml.rels` 的判斷）
  改用與 `PackageInspector` 相同、經 XML parser 解碼過的關係 id 集合比對，不再用原始文字
  的子字串搜尋**（#142）。過去只要來源 rels 裡出現一段「看起來像宣告」的**註解**（例如
  `<!-- Id="rId9" -->`），或關係 id 用字元／實體參照書寫（`rId&#57;`），子字串比對就會誤判
  「這個關係已經存在」，於是新插入的圖片／頁首／頁尾／超連結關係完全不會被寫進 rels——存檔
  仍回報成功，但該關係已靜默消失。現在改成對照解碼後的 id 集合，註解與跳脫寫法都會被正確
  判斷為「這是新的」；若封裝裡的 rels 含有註解或跳脫寫法而導致合併本身無法安全進行，會改為
  具名拒絕存檔（而不是像過去那樣悄悄丟掉關係）。
- **關係合併不再對已經跳脫過的 `Type`／`Target`／`TargetMode` 值重複跳脫**（#148）。
  overlay 模式下，來源 rels 裡未被型別模型管理的 relationship（theme／webSettings／
  customXml 等）在合併時會原封不動地帶著原始屬性文字寫回，不再拆解成欄位後重新跳脫——
  過去若這類欄位含有字元或實體參照（例如 `Target="a&#47;&#62;b.xml"`），每次觸發 rels
  重寫都會多包一層 `&amp;`，跳脫層數隨儲存次數持續累加。
- **`DocxWriter` 的輸出可以逐位元組重現**（#151）。zip entry 的修改時間改為固定值，所以帶有自身 `created`／`modified` 的文件（所有從檔案讀入的文件）不需任何設定，兩次存檔的位元組就相同。沒有時間戳的新文件，`docProps/core.xml` 預設仍記錄存檔當下的時間；需要逐位元組比對時，把新增的 `WordDocument.timestampForUnsetProperties` 設為固定值。

### 升級注意

- 關閉底線後的輸出多了一個 `<w:u w:val="none"/>`（#189）。依賴「關閉底線就是移除 `<w:u>`」的呼叫端或位元組比對工具會看到差異；讀回時 `underline` 為關閉。

## [3.17.0] - 2026-09-28

### Added

- **解壓與讀取有大小上限了（#130、#157）**：`ZipHelper.unzip`／`ZipHelper.Limits` 新增單一
  entry 上限、封裝總量上限、壓縮比上限（500×）、entry 數上限（50000）。`DocxReader.read`／
  `PackageInspector.imageConsistencyReport`／`RawPartChannel.readAllParts` 都新增可選的
  `limits:` 參數，未指定時沿用預設值，行為完全向下相容。宣告值與解壓後實際位元組數各擋
  一次（央目錄可能說謊）；**新增 `ExtractionBudget` 在解壓「進行中」即時計數並中止**
  （#157），宣告過小、實際遠大的封裝不會把整份內容先寫到磁碟才被拒絕，超出上限後最多只多寫
  一個 16 KiB 區塊。`ZipHelper.readPart` 在讀入單一 part 前先檢查檔案大小，擋住把展開後的
  part 整份讀進記憶體再解析所造成的 RSS 暴漲（PoC：0.56 MB 檔案膨脹到 1.7 GB RSS）。
  `RawPartChannel.readAllParts`（`macdoc word render --verify-against`、`execute_script`／
  `export_script` 的 `source_path` 等入口）同樣補上宣告與實際位元組數（逐區塊即時檢查）、
  entry 數上限（#107）。

  **升級注意——上限值與如何覆寫**：

  | 上限 | 預設值 | 依據 |
  |---|---|---|
  | 單一 entry（`maximumEntryBytes`）| 512 MB | 單張未優化 300 dpi A4 點陣圖約 26 MB，約 20× 餘裕 |
  | 封裝總量（`maximumTotalBytes`）| 4096 MB（4 GiB）| 內嵌約 200 張 300 dpi 掃描圖的論文或報告約 1–2 GB，約 2–4× 餘裕 |
  | 壓縮比（`maximumCompressionRatio`）| 500× | 真實語料（738 份文件）最高 117.8×，4.24× 餘裕 |
  | 單一 part 讀入記憶體（`maximumPartBytes`）| 512 MB | 與單一 entry 同值（「一個 part 不會比一個 entry 大」，非獨立量測）|
  | entry 數（`maximumEntryCount`）| 50000 | 無語料依據，純粹餘裕判斷（真實文件通常數十到數百個 part）|

  超過上限的合法大文件會被拒絕，這是代價本身，不是副作用。有理由的呼叫端可自行覆寫，三個
  入口（`DocxReader.read(from:limits:)`、
  `PackageInspector.imageConsistencyReport(of:/ofPackageAt:/extracting:listSubpaths:listDirectory:limits:)`、
  `RawPartChannel.readAllParts(from:limits:)`）皆可傳入自訂的 `ZipHelper.Limits(...)`，
  例如 `ZipHelper.Limits(maximumTotalBytes: 8 * 1024 * 1024 * 1024)`。

  **上限值的依據**：738 份真實文件都是小文件，無法代表大文件的需求，所以單一 entry 與封裝
  總量改以「內嵌大量掃描圖的論文或報告」估算：單張 300 dpi A4 未優化點陣圖約 26 MB；真實 Word
  文件內嵌的多是壓縮後的 JPEG/PNG（單張約 5–10 MB），200 張約 1–2 GB。**真正擋住 zip bomb 的是
  壓縮比上限**：真實圖片不會被 DEFLATE 壓出離群的高比值，而一個真的這麼大的封裝必須真的寫出
  那麼多位元組，成本不會被放大，所以放寬總量與單一 entry 上限不會削弱這一層防護。

### Fixed

- **`ZipHelper.zip(_:to:)` 目的地若為既有目錄，不再遞迴刪除整棵樹**（#110）。過去
  `fileExists(atPath:)` 只回答「這裡有東西」，不分辨是檔案還是目錄，目錄存在時同樣進入
  刪除分支；現在改用型別感知的檢查，目的地是目錄時直接拒絕，不論該目錄底下裝了什麼。
- **`writeAuthoringPackage` 在建立目錄或寫檔前，一律驗證 part 路徑安全**（#93）。
  `apply(operations:)` 雖已對 `.carryPart` 路徑做過 `isSafeRelativeOOXMLPath` 檢查，但
  `carriedParts` 是 `public internal(set)`，`SyncOrchestrator` 會直接從 Word 寫出的封裝讀出的
  part 指派給它，這條路徑完全繞過上述檢查。現在寫入邊界本身（`writeAuthoringPackage` 的
  `write` 內部函式）不論路徑如何進入 `carriedParts`，一律驗證安全相對路徑並額外做一次
  標準化路徑的目錄包含檢查。
- **`ZipHelper.unzip` 的 entry 路徑檢查改為套用 `isSafeRelativeOOXMLPath`**（#145），
  不再是手刻的子集。舊檢查只在 `..` 這一種形狀上守住，百分號編碼跳脫
  （`%2e%2e`、`%2f`、`%5c`）、反斜線分隔的 `..`、控制字元、超長路徑都會漏放；macOS 上這兩者
  目前都到不了跳脫（ZIPFoundation 解壓時不解碼 `%2e`、也不把 `\` 當作路徑分隔符），
  屬於加固而非補洞，但現在全庫只剩一份「安全相對路徑」定義，而且是較嚴格的那份。
- **`PackageInspector` 宣告的圖片關係與 reader 實際載入的不再有落差**（#143）。
  掃描 rels 的 `Type` 屬性時，判準從 `hasSuffix("/image")`（同時吃到 transitional 與
  strict OOXML 兩種命名空間）改為與 reader 的 `RelationshipType.image` 精確比對（只認
  transitional URL）；strict 命名空間的封裝過去會被 inspector 宣告成「有圖片關係」，但 reader
  根本不會把它載入 `WordDocument.images`，造成看似存在、其實從未被讀取的幻影孤兒。
- **`XmlTreeReaderError` 現在有 `errorDescription`**（#146）。過去這個列舉沒有
  `LocalizedError` 實作，`DocxReader` 十餘處呼叫 `XmlTreeReader.parse` 的地方也都沒有
  接住它，rels 引號不成對等畸形輸入會讓它原封不動地逸出到呼叫端，`String(describing:)`
  只印得出案例名稱與一個位元組偏移量（例如 `unexpectedEOF(at: 248)`），沒有任何說明。
  現在每個案例都補上一句人類看得懂的原因（仍保留位元組偏移量方便除錯），嵌入訊息的輸入內容
  （非預期字元、標籤名、實體參照）一律先經過 `ZipHelper.displayName` 的跳脫與 480 字元上限——
  這些欄位來自攻擊者可控、長度不受限的輸入。錯誤型別本身不變（既有的逐案例比對測試不受影響）。目錄 entry 帶不含 owner-write 的權限位
  （如 0500）導致解壓中途 EACCES 的部分，3.7.0 起已由 `ZipHelper` 統一包成具名的
  `WordError.invalidDocx`，不再逸出裸 POSIX／Cocoa 錯誤——這部分經查證確認已解決，
  本次僅補上 `XmlTreeReaderError` 這一層。
- **`XMLParser` 自己的解析錯誤文字，經過與封裝 entry 名稱相同的跳脫與長度上限**（#150）。
  `RawChannelSlotSurgery` 對手術後 `word/document.xml` 做的健全性檢查，過去把
  `parser.parserError` 原封不動地嵌進錯誤訊息；對抗性輸入可讓這段文字長達數千字元、數千行
  （PoC：relationship id 塞 9000 個 `&#1;` 參照，讓錯誤文字膨脹到 441000 字元）。現在改走
  `ZipHelper.displayName`，套用與封裝 entry 名稱、relationship id 相同的跳脫與 480 字元
  上限。

  同一套跳脫也套用到另外兩處把輸入內容嵌進錯誤的地方：`XMLHardeningError.invalidAttributeName`／
  `.attributeValueTooLarge` 的屬性名稱（NameChar 規則只限字元類別、不限長度）；`DocxReader`
  寫入公開屬性 `document.xmlTreeLoadFailures` 時改用 `error.localizedDescription`——原本的
  `String(describing: error)` 走 Swift 對列舉關聯值的反射輸出，會繞過 `errorDescription`
  逐字洩漏原始內容。

### Known limitation

- **目錄 entry 帶不含 owner-write 的權限位時，即使封裝內容完整可讀，仍會整份被拒絕**
  （#147）。根因是 ZIPFoundation 的 `unzipItem` 會把封裝宣告的權限位套用到解壓出的目錄，
  子項目排在該目錄 entry 之後時就會 EACCES；唯一的修法是不再整體依賴 `unzipItem`、改成
  自行走訪並套用權限，這會重新碰觸 #137–#139 十餘輪刻意維持不動的解壓核心路徑。
  真實 Word 文件不含這種 entry（1025 份語料 0 命中），fail-closed 本身安全，此次評估後
  判定不值得為一個可用性問題承擔重寫解壓路徑的風險，留待專門的後續改動處理。

## [3.16.2] - 2026-09-28

### Fixed

- **巢狀表格文件在 debug build 下存檔會讓行程因 stack 溢位當掉**（#195）。實測情境：對一份兩層巢狀表格文件的最外層儲存格編輯後存檔，debug build 3/3 次 `EXC_BAD_ACCESS`；backtrace 總共只有 29 個 frame、`Table.toXML` 只遞迴 3 層。根因不是遞迴太深，而是這條路徑上的 frame 太大：`Paragraph.toXMLSortedByPosition()`（每個從文件讀入的段落都走這條路）把十多個迴圈的區域變數擠在同一個函式，`-Onone` 下每個變數各佔一個 stack slot；`TableCell.toXML()` 又把整個 `Paragraph` 結構跨越遞迴呼叫留在 stack 上。而呼叫端（例如 che-word-mcp）的存檔跑在 Swift concurrency 的工作執行緒上，stack 只有約 512 KB，不是主執行緒的 8 MB。現在把這些函式拆成 `@inline(never)` 的小函式，跨遞迴邊界只傳已組好的字串：同一份三層文件在 debug build 下所需的最小 stack 從約 536 KB 降到 200 KB 以下，五層（讀取端上限）約 210 KB。序列化輸出位元組不變。release build 在五層以內修正前後都能正常存檔。
- **寫出端新增巢狀深度上限 `Table.maxSerializationDepth = 10`**（#195），依「512 KB 執行緒、debug build」的實測餘裕選定，作為 stack 溢位的最後防線。

### 已知限制

- 超過 10 層的巢狀表格存檔時，多出的層會被略過，**不會丟錯，`DocxWriter.write` 仍回報成功**。讀取端上限是 5 層，che-word-mcp 的 `insert_nested_table` 也限制 5 層，所以只有直接用公開 API（`TableCell.nestedTables`）建構超過 10 層結構的呼叫端會碰到；改為寫入前具名失敗追蹤於 #196。

## [3.16.1] - 2026-09-28

### Fixed

- **`setRunFormatInRange` 切出的片段前後有空白時，Word 顯示時字會黏在一起**（PsychQuant/macdoc#232）。切分 run 時，新片段的 `<w:t>` 沒有補上 `xml:space="preserve"`；原本的 `<w:t>` 空白都在中間所以不需要這個屬性，但切開之後「The 」的結尾、「 word」的開頭都有空白，Word 會忽略沒有這個屬性的前後空白，畫面變成「TheTARGETword」。現在前後有空白的片段一律帶上 `xml:space="preserve"`。以 3.16.0 發布的 macdoc binary 實跑時發現。

## [3.16.0] - 2026-09-28

### Added

- **新操作 `Operation.setRunFormatInRange`／`OOXMLEdit.setBoldInRange`**（PsychQuant/macdoc#232）：以「段落 ElementID ＋ `substring`（可指定第幾次出現，預設第 1 次）」定位段落中的一段文字並套用格式。過去只能對單一 `<w:r>` 套格式（`setBold`／`setRunFormat`），指向段落一律失敗。
  - 範圍邊界落在 run 中間時就地切分 run；切出的每一段保留原 run 的全部格式（含未建模的 `<w:rPr>` 子元素），只有比對到的文字被改動。邊界剛好落在 run 邊界時不切分、直接改該 run。
  - 切分後只有第一個片段（依文件順序）保留原 run 的 ElementID，其餘片段以該次操作的 `opID` 決定性地衍生新 ID（新的公開 API `ElementID.derivedFragmentID(fromOpID:index:)`），所以文件內不會出現重複 ID，重播同一份 op-log 會得到相同的 ID。
  - 可比對的範圍只在「簡單 run」之間：`<w:rPr>` 加上恰好一個 `<w:t>`，可另帶一個 `<w:lastRenderedPageBreak/>`（切分後只留在一個片段）。段落層級的零寬標記（`proofErr`、書籤、註解範圍、`permStart`／`permEnd`、移動範圍標記，共 11 種的封閉清單）視為透明、原位保留。插入與刪除修訂、超連結、SDT、含多個 `<w:t>` 的 run 視為邊界：比對範圍碰到它們時明確拋錯，錯誤訊息指名擋住的是哪一種，不會把兩側文字當成相鄰。`<w:del>` 裡的文字不算在可比對的文字中。
  - 目前只實作 `bold`；`RunFormatPayload` 的其他欄位若不是 `nil` 會明確拋錯，不會靜默忽略。`value: false` 寫出明確的 `<w:b w:val="0"/>`，覆蓋樣式的粗體（與 #161 一致）。
  - 找不到 `substring`、`substring` 為空、段落不存在時拋出帶具體原因的錯誤。

### Fixed

- **`ReducerError` 的錯誤原因不再在上層遺失**（PsychQuant/macdoc#232）：`ReducerError` 補上 `LocalizedError`。過去 `localizedDescription` 被橋接成通用的 NSError 訊息（「… ReducerError error 1.」），`WordDocument.apply` 包裝 reducer 失敗時只剩「error 1」，看不到真正原因（例如「setRunFormat target must be <w:r>」）。現在四種錯誤都有對應的說明文字。

## [3.15.0] - 2026-09-27

### Added

- **測試防呆：來源不得再出現 host-absolute fixture 路徑**（#162）。新增守門測試掃描
  `Tests/`／`Sources/`／`scripts/` 下所有 `.swift` 檔，偵測寫死的本機使用者目錄路徑；
  找不到 repo 根目錄時測試本身會失敗（不是安靜跳過）。`V1BenchmarkTests` 與
  `Issue66HeaderVMLProbeTests` 兩處殘留的本機路徑／專屬環境變數一併遷移到共用的
  `TemplateFixtureGate`（`MACDOC_TEMPLATE_DIR`）。
- **測試防呆：reader namespace 洩漏偵測邏輯收斂為共用 helper**（#152）。新增
  `ReaderNamespaceLeakProbe`（root／snapshot／leaked 判定）與
  `XCTestCase.readAutoClosing(from:)`——透過 `DocxReader` 開檔時自動在
  `addTeardownBlock` 註冊 `close()`，避免測試忘記關檔而在共用的 reader 暫存命名空間
  留下大量殘留目錄。既有三處重複實作的洩漏偵測邏輯改為呼叫共用版本。
- **測試防呆：`macdoc` 版本落地**（#111）。`MdocxFixtureCorpusTests` 的 reverse-CLI
  斷言（Requirement 15）改為先確認本機 `macdoc` 版本達到下限，未達下限或找不到執行
  檔時清楚 skip 並附上「需要版本／目前版本」，不再讓過舊或缺失的 `macdoc` 顯示成
  來源回歸或含糊的「command not found」。
- **測試覆蓋：canonical 5-run SEQ 邊界案例**（#29、#30、#31）。補齊 `SEQ Table` 識別字、
  19 段混合 Figure／Table 的計數累加、同段落多個 canonical SEQ、缺結尾 fldChar 的
  截斷 span 等邊界情境。
- **防禦性強化：canonical 5-run 解析改為逐片段掃描**（#32）。`FieldParser` 對
  begin／instrText／separate／end 訊號的偵測不再對每個 run 先配置一份 joined
  字串，新增大量空白 run 的防禦性效能測試。
- **具名判別式：baked-form／canonical cached run**（#33）。`WordDocument.updateAllFields`
  抽出 `isBakedFormCachedRun(_:)`，並新增 round-trip 前後兩種快取 run 形態的覆蓋
  測試，避免未來 refactor 讓 canonical 快取 run 被誤判成 baked form。
- **測試覆蓋：header／footer／footnote／endnote 容器的巢狀 SDT-表格與多實例情境**
  （#51、#52、#53、#54）。補齊 `.contentControl` 包 `.table` 的四個容器覆蓋、
  endnote 的 `modifiedParts` 斷言、多個 header／footnote／endnote 實例的計數器
  累加與共用 dirty-bit 情境。
- **段落框線／底色的 typed 模型補上 theme 色、`bar` 邊、`shadow`、`frame`**
  （PsychQuant/ooxml-swift#179）。#176 已讓 `DocxReader` 把 `<w:pBdr>`／`<w:shd>` 讀進
  typed 欄位，未被指派時原樣輸出來源原文；但 typed 模型本身表達不了 `themeColor`／
  `themeTint`／`themeShade`、`shadow`、`frame`（每邊都有）、`bar` 邊，以及底色的六個
  `theme*` 屬性，所以只要 `border`／`shading` 被指派過一次（即使設回同一個值、或只改其中
  一邊），來源原文就被捨棄、改走 typed 輸出，這些屬性隨之消失。現在 `ParagraphBorderStyle`
  補上 `themeColor`／`themeTint`／`themeShade`／`shadow`／`frame`，`ParagraphBorder` 補上
  `bar`，`CellShading`（`ParagraphShading` 的底層型別）補上對應六個 `theme*` 屬性；
  `DocxReader` 讀入、`toXML()` 依序輸出。已知限制：`CellShading` 的 theme 欄位目前只有
  段落底色的讀取路徑（`parseParagraphShading`）會填入；表格儲存格底色（`w:tcPr/w:shd`）
  的讀取路徑尚未涵蓋，欄位對表格一律 nil，不影響既有輸出，但也代表儲存格底色的 theme
  屬性仍有本文件所述的同一種遺失風險（留待未來處理）。

### Fixed

- **執行任何 typed 編輯存檔後，其他未觸及的文字執行（run）會丟掉模型沒有欄位的 `<w:rPr>`
  子元素**（PsychQuant/ooxml-swift#164）。`<w:bCs>`、`<w:iCs>`、`<w:vanish>`（隱藏文字）等
  `RunProperties` 沒有對應欄位的屬性，只要文件裡任何一段落被 `updateParagraph`／`replaceText`／
  che-word-mcp 的 `format_text` 編輯過，就會讓整份 `word/document.xml` 用 typed model 重新
  序列化，連沒被碰到的執行也一起遭殃——`<w:vanish/>` 一旦被拿掉，隱藏文字就變成可見文字，且
  沒有任何警告。現在 `DocxReader` 會把這些未建模的子元素原樣保留下來，存檔時照原順序放回去；
  已知限制：目前只涵蓋直接掛在 `<w:rPr>` 下的子元素（`RawElement` 承載，同一套機制已用於
  `Run.rawElements` 與 `ParagraphProperties.rawChildren`）。
- **屬性值裡的換行／CR／tab 經 typed 重新序列化後寫成字面字元，下一次解析就變成空白**
  （PsychQuant/ooxml-swift#165）。XML 1.0 規格規定：屬性值裡的字面換行等空白字元，任何
  正規的 parser 讀回時都會正規化成單一空白；只有寫成字元參照（`&#10;`／`&#13;`／`&#9;`）才能
  存活。`escapeXMLAttribute`（`Models/*.swift` 廣泛使用的 typed 輸出跳脫函式）、
  `DocxWriter` 文件根標籤的屬性跳脫，以及圖片替代文字 `wp:docPr/@descr`／`name` 的跳脫，
  都只處理 `& < > " '` 五個字元，沒有處理這三個空白字元。第一次存檔看起來沒事（原始的字元
  參照被解碼成真正的換行，重新輸出時又寫成字面字元，位元組雖變了但內容還對），但接下來
  只要再解析一次，該屬性值就被正規化掉、內容永久性改變。現在這三處都會把這三個字元轉成
  字元參照。**R2 更新（獨立審查 finding F2）**：同一缺陷類別在既有程式碼的其他屬性值
  寫出路徑一樣存在——書籤名稱（`Bookmark.escapeXML`）、註解作者／縮寫
  （`Comment.escapeXML`）、追蹤修訂作者（`Revision.escapeXML`，`<w:ins>`／`<w:del>`／
  `<w:moveFrom>`／`<w:moveTo>`／`<w:rPrChange>`／`<w:pPrChange>`／`<w:cellDel>`／
  `<w:cellMerge>` 共用）、內容控制項的 `alias`／`tag`／`displayText`／`w15:val`／
  `prefixMappings`／`xpath`／`storeItemID`（`Field.swift` 11 個各自獨立的 `escapeXML`／
  `escapeXMLForField`）、超連結的 `tooltip`／`anchor`／自訂屬性（`Hyperlink.escapeXML`，
  審查清單未列出、由本次 grep 盤點另外找到）、容器根標籤 xmlns（`ContainerRootTag.escapeAttr`，
  即上一段「已知限制」點名的那個）、`DocxWriter` 的關聯 `Target` 屬性、`[Content_Types].xml`／
  `.rels` 覆蓋層的屬性（`ContentTypesOverlay`／`RelationshipsOverlay` 的 `escape`）——全部
  已改為委派給同一個已修好的 `escapeXMLAttribute`，不再各自維護一份只處理 `& < > " '`
  五個字元的複本。已知限制：僅供元素文字內容跳脫、從未用於屬性值的 `escapeXML`
  （`Footer`／`Footnote`／`Run`／`MathComponent` 等——文字節點的字面換行本身合法，不受
  此規格條款影響）不在此次調整範圍，未強制統一以避免無關改動。
- **`<w:sectPr>` 自己的 rsid 屬性經 typed 重新序列化後消失**（PsychQuant/ooxml-swift#112）。
  `w:rsidR`／`w:rsidRPr`／`w:rsidSect` 是直接掛在 `<w:sectPr>` 標籤本身的屬性（不是子元素），
  過去讀取時完全沒被看到，任何一次分節重新序列化都會讓它們消失。對排版沒有影響，但 Word
  的文件比較／合併功能靠這些屬性辨認修訂工作階段，遺失代表這份出處資訊回不來。現在
  `SectionProperties.rsidAttributes` 原樣保留 `<w:sectPr>` 自身所有 `rsid*` 屬性
  （涵蓋整個 `AG_SectPrAttributes` 群組，不只issue原本點名的三個），`toXML()`／
  `toSectionBreakXML()` 依固定順序寫回開頭標籤。已知限制：段落／文字執行／表格列層級
  也各自有自己的 rsid 屬性家族（`w:rsidP`、`w:rsidR`、`w:rsidRPr`、`w:rsidTr` 等），一樣會
  在 typed 重新序列化時消失，本次修法範圍僅止於 `sectPr`；已在真實文件上量到編輯前後
  幾乎全數消失（`w:rsidR` 168→1、`w:rsidRPr` 257→1，見 PsychQuant/ooxml-swift#185），
  追蹤留待該張 issue 處理。
- **Tree-backed Edit API 的 `setBold(false)` 直接刪掉 `<w:b>`，讓套用了粗體樣式的段落／文字
  執行沒辦法真正取消粗體**（PsychQuant/ooxml-swift#161）。`OperationReducer.setBooleanRunProperty`
  對 `enabled == false` 呼叫的是刪除元素，而不是寫明確關閉值；對繼承自 Heading 或粗體字元樣式
  的文字執行來說，刪掉 `<w:b>` 反而讓它重新繼承樣式的粗體，`setBold(false)` 在最需要生效的
  情況下變成沒有作用。現在改成寫 `<w:b w:val="0"/>`（明確關閉），與 #115 替 `RunProperties.toXML()`
  訂下的慣例一致；重新開啟時（`enabled == true`）會清掉先前留下的 `w:val="0"`，避免殘留互相
  矛盾的屬性。同一函式也管 `setItalic`，一併受益。
- **`updateCell` 對含多個段落的儲存格，只保留第一段，其餘段落靜默丟失**
  （PsychQuant/ooxml-swift#182）。呼叫端只想更新格子文字，`updateCell` 卻把整個
  `paragraphs` 陣列換成單一新段落，同格其餘段落連同格式一起消失，同時照常回報成功。
  決定採用 issue 討論的選項 A：`updateCell` 只改寫第一段（索引 0），其餘段落原樣保留；
  需要定址特定段落請改用 `updateCellParagraph`（che-word-mcp#194）。此決定同時記在
  `updateCell` 的 doc comment 裡。
- **含巢狀表格的儲存格，每經一次 typed 重新序列化就多長一個空段落，沒有上限**
  （PsychQuant/ooxml-swift#155）。`TableCell.toXML()` 只要儲存格有巢狀表格就無條件在
  表格後補一個空段落——註解寫「缺的時候才補」，程式碼其實從不檢查。因為 model 不記錄段落與
  巢狀表格的相對順序（`paragraphs` 一律排在 `nestedTables` 之前輸出），來源裡表格後面那個
  OOXML 規格要求的空段落，被讀成一個普通的「表格前」段落，於是每存一次檔，就把它留在原地、
  再無條件多補一個——如此往復，不受限制地長下去。現在如果儲存格最後一個段落沒有任何
  run，就重複使用它作為表格後的段落（搬到巢狀表格之後），不再留在原地又另外新增，讓重複
  存檔具備冪等性。已知限制：這是局部修法，不是本族問題（#133／#129）需要的架構修正——如果
  剛好有一個「沒有 run 但帶特定格式」的段落原本刻意放在表格前的最後一個位置，會被搬到表格
  後面，這個取捨是 issue 本身認可的範圍。

## [3.14.0] - 2026-09-27

### Fixed

- **表格編輯後存檔，未觸及的列/格會靜默丟格式**（PsychQuant/che-word-mcp#185、PsychQuant/che-word-mcp#224）。
  `DocxWriter` 只要文件裡任何一個 typed 編輯把 `word/document.xml` 標記 dirty，就會用 typed model
  重新序列化**整份**文件；typed model 對某些既有 XML 讀不進來或沒有欄位可放的內容，因此從**所有**
  未觸及的表格一起消失，不只是被編輯的那一格——這正是三張 issue 都描述的「零編輯 round-trip 沒事、
  一編輯就全域遭殃」的共同放大機制：
  - **垂直合併續格 `<w:vMerge/>`（無 `w:val`）讀不進來**（che-word-mcp#185）。OOXML 允許省略 `w:val`
    表示 continuation（ECMA-376 Part 1 對 `w:vMerge` 的定義），是 Word／python-docx 產生續格最常見的寫法，但
    `DocxReader.parseTableCellProperties` 原本要求 `w:val` 存在才設定 `verticalMerge`，讀不到就當
    `nil`，整份重寫時把續格從所有列一起剝掉。現在讀入時把無 `w:val` 的 `<w:vMerge/>` 視為
    `.continue`；寫出時 `.continue` 一律輸出裸 `<w:vMerge/>`（不帶 `w:val`），貼近真實文件的來源
    字節，`.restart` 維持既有的顯式 `w:val="restart"`。
    **位元組變動（照實揭露）**：來源若以明確的 `w:val="continue"` 寫續格，任何其他 typed 編輯觸發整份重寫後，該格會被寫成裸 `<w:vMerge/>`。兩者在規格上語意相同，但檔案位元組會改變；Word 產生的文件本來就用裸形式，不受影響。
  - **`update_cell` 對空段落（無 run）的 cell 丟掉既有 `pPr`**（che-word-mcp#224a）。官方表單裡待填寫
    的欄位常是「無 run 但仍帶 `pPr`」的段落（樣式、精確行距、對齊、東亞字型預設），`updateCell` 原本
    直接用 `Paragraph(text:)` 建一個全新段落蓋掉整個 `paragraphs` 陣列，連 `pPr` 一起丟棄。現在比照
    `updateCellParagraph`（che-word-mcp#194）已驗證的做法：就地改既有段落的 `.runs`，`.properties` 原樣保留。已知限制：多段落儲存格經 `updateCell` 仍只保留第一段（v3.13.0 就存在，追蹤於 PsychQuant/ooxml-swift#182）。
  - **表格列屬性 `<w:trPr>` 沒有 `jc` 欄位、`heightRule` 為 `nil` 時被無中生有補上 `w:hRule="auto"`**
    （che-word-mcp#224b）。`TableRowProperties` 原本沒有欄位能放列級水平對齊（`<w:trPr><w:jc>`），讀寫
    兩端都直接漏掉；`TableRow.toXML()` 把「來源沒有 `w:hRule`」跟「明確要 auto」混為一談，任何原本沒寫
    `w:hRule` 的 `<w:trHeight>` 存檔後都會被加上該屬性。現在補上 `justification: Alignment?`（讀寫皆
    支援，沿用 `TableProperties.alignment` 已在用的列舉），且 `heightRule == nil` 時不再輸出 `w:hRule`
    （OOXML 對該屬性的規格預設值本來就是 `auto`，語意不變）。順手修：稽核 `CT_TrPrBase` 時發現
    `<w:hidden/>` 跟既有 `isHeader`／`cantSplit` 同形狀（純布林旗標），一併補上；`cnfStyle`、`divId`、
    `gridBefore`／`gridAfter`、`wBefore`／`wAfter`、`tblCellSpacing`、`ins`／`del`／`trPrChange` 等其餘
    `CT_TrPrBase` 子元素仍是已知缺口，留待未來處理。

## [3.13.0] - 2026-09-25

### Fixed

- **`w:pPr` 子元素依 ECMA-376 `CT_PPr` schema 順序輸出**（PsychQuant/ooxml-swift#175）。`ParagraphProperties.toXML()`
  過去以固定、非 schema 的順序輸出（pStyle → numPr → jc → spacing → ind → keepNext → … → rawChildren → rPr），
  `jc` 寫在 `spacing`／`ind` 之前、#168 的 `rawChildren` 一律擠在 typed 欄位之後。現在 typed 欄位與 `rawChildren`
  依元素名稱排進同一張 `CT_PPr` 位置表（ISO/IEC 29500-4 transitional `wml.xsd`，與 python-docx `CT_PPr._tag_seq`
  核對）；來源本來是 schema 順序、且每個 typed 元素的屬性都在 typed 模型表達範圍內的段落，typed 重新序列化後
  pPr 逐位元組等於來源（typed 元素本身丟屬性的既有缺口——例如 `w:ind` 的 `w:firstLineChars`、`w:spacing` 的
  `w:beforeLines`——不在本次範圍）。表外子元素（`w14:`／`w15:` 擴充、
  `mc:AlternateContent`、與 schema 同名但不同命名空間的 `w14:jc`）的規則：讀進來的，以元素身分（XML 相等、依序
  對應）找回讀取時記下的錨點，緊接在來源中前一個 schema 已知兄弟的位置之後、沒有前一個就放最前——呼叫端之後增刪
  `rawChildren` 或移除錨點元素都不會讓它移動；沒有讀取紀錄的（呼叫端自組或新加入）`mc:AlternateContent` 佔它
  `mc:Choice`／`mc:Fallback` 第一個 `w:` 子元素的位置（經 MCE 處理後仍是合法順序），其他則以 `rawChildren`
  陣列中的前一個 schema 已知元素為錨、沒有就放最前。同時：
  `ParagraphBorder.toXML()` 改依 `CT_PBdr` 順序（top, left, bottom, right, between）；reader 的 raw 捕捉改以
  qualified name 判斷是否為已建模元素（`w14:jc` 過去被當成 `w:jc` 丟掉）、並以自閉合寫法保存空元素。
  **輸出位元組會改變**：typed 重新序列化的 pPr 子元素順序不同（語意不變）。`Issue168PPrRawChildrenTests`
  一處期望值隨之由來源順序改為 schema 順序。見 `PPrSchemaOrderTests`。

- **段落框線（`w:pBdr`）與網底（`w:shd`）讀進 typed 欄位，typed 重新序列化不再遺失**（PsychQuant/ooxml-swift#176）。
  `DocxReader.parseParagraphProperties` 過去從未讀這兩個元素，#168 的 raw 捕捉又刻意排除它們，所以任何觸發
  `markTypedDirty("word/document.xml")` 的 typed 編輯都讓**整份文件**的段落框線與網底消失（樣式的 pPr 同理）。
  現在讀進 `ParagraphProperties.border` / `.shading`。typed 模型表達不了來源的全部內容（沒有 theme 色、
  themeTint／Shade、shadow、frame、`bar` 邊，`ParagraphBorderType`／`ShadingPattern` 只涵蓋少數值），所以
  同時保存來源原文：讀取後**沒被指派過**就原樣輸出原文（每個屬性都在）；任何指派（setter、直接指派、
  `merge(with:)` 取用呼叫端自組的值）都清掉原文、改走 typed 輸出——即使新值剛好等於有損的投影（例如來源
  `pct10` 投影成 `pattern: nil`，`setParagraphShading` 省略 pattern 時仍會輸出 `clear`）；設成 nil 就不輸出。
  不會把「整個遺失」換成「部分遺失」。兩者仍留在 raw 捕捉的排除集合，setter 之後只有
  一份。投影規則：來源有元素就是非 nil；邊的 `w:val` 對不上 enum 則該邊不投影；缺席的 `color` → "auto"、
  `space` → 0、`sz` → 0，`w:shd` 缺 `fill` → "auto"、`val` 對不上 enum → `pattern` 為 nil。
  **行為改變**（下游可見）：
  - 讀進來的段落 `border`／`shading` 不再永遠是 nil；讀出 typed 值、改一個欄位再寫回（read-modify-write）會走
    typed 輸出，typed 表達不了的屬性在這條路上不保留（讓 typed 模型能表達這些屬性，追蹤於 PsychQuant/ooxml-swift#179）。
  - **`ParagraphProperties` 的 `==` 語意改變**：它現在包含 internal 的來源原文（`sourceBorder`／`sourceShading`，
    以及 #175 的表外子元素錨點），所以讀進來、帶框線／網底（或表外子元素）的段落，與呼叫端自組、typed 值相同的
    段落不再 `==`；`Paragraph` 的 `==` 因為比較 `properties` 也跟著改變。讀進來的段落彼此比較、以及經
    輸出再讀回的比較仍然相等。以 `==` 判斷「格式是否相同」的下游程式要注意（本 repo 與 che-word-mcp、
    md-to-word、html-to-word 已盤點，沒有受影響的用法）。
  - word-to-md-swift 的 `MetadataCollector`（`hasBorder`／`hasShading`）現在會為讀進來的文件輸出段落框線與網底
    metadata（以前永遠沒有）；只有投影不了的邊（例如只有 `bar`）的 pBdr 會輸出全空的 `ParagraphBorderMeta`。
  見 `PPrBorderShadingReadTests`。

### Tests

- **線性時間測試改以規模比例斷言，不再對絕對秒數斷言**（PsychQuant/ooxml-swift#174）。
  `testCharacterReferenceCauseIsNamedForQuotedAndSpacedSpellingsAndStaysLinear` 的 `< 5.0 s` 在機器負載高時
  （6.8 s、7.86 s、12.96 s）與改動無關地失敗。新增 `XCTAssertScalesLinearly`（`Tests/.../Helpers/ScalingAssertion.swift`）：
  輸入在 n 與 4n 各建一次（不計時）、交錯各量 5 次，量**本執行緒的 CPU 時間**（`CLOCK_THREAD_CPUTIME_ID`，
  被搶占與等待排程的時間不算）、取**最小值**（干擾只會讓時間變長），斷言比值 < 8（線性約 4、平方約 16）；4n 的
  最小值低於 50 ms 時不判比值。會被判定的呼叫點 n 端約 100 ms。另外 7 處「其實是在宣稱線性」的秒數上限一併改成
  比例，writer 拒絕之外另補一個讀取端（`DocxReader.read`）的比例斷言；一處「不得等到逾時」改成計數（`acquire`
  只被呼叫一次）；一處依賴 3 秒時間窗的跨行程鎖測試改成握手（子行程持鎖直到 stdin 關閉）；兩處本質上是牆鐘時間
  的上限（實體展開炸彈的防 hang、鎖逾時）保留並註明理由、放寬到仍能區分兩種結果的值。以暫時注入的平方時間版本
  實測過抓得到回歸。（第一版量牆鐘時間、取中位數，獨立審查在並行負載下量到誤報，已改。）
  thread CPU 看不到被派到其他執行緒的工作，所以斷言同時記錄 process CPU：被量的工作若跑到其他執行緒
  （process CPU 超過 thread CPU 的 1.5 倍），直接失敗並說明原因，不用少算的 thread CPU 判定而默默通過。
  第二輪審查把一段平方時間的工作搬到 `DispatchQueue.global()` 上執行，舊版 thread CPU 比值 4.46、照樣通過；
  現在以「process/thread CPU 79.83」失敗。正常執行時比值是 1.00–1.01。

## [3.12.0] - 2026-09-25

### Added

- **`ReverseExtractor.paragraphsOnly(url:slots:)`**（PsychQuant/ooxml-swift#172）。docx → paragraphs-only
  `.mdocx.swift` 腳本（段落文字 + `pStyle`，其餘 body-level 內容一律省略）的單一函式庫實作，取代 macdoc CLI
  `word reverse --paragraphs-only` 與 che-word-mcp `export_script(paragraphs_only: true)` 兩份各自維護、
  依 #227 說明是逐行照抄的實作。回傳腳本文字與被略過的區塊清單，略過原因是新增的封閉 enum
  `ReverseExtractor.OmittedBodyBlockReason`（`table` / `contentControl` / `bookmarkMarker` /
  `rawBlockElement(name:)`，逐一對應 `BodyChild` 除 `.paragraph` 外的四個 case，無 `default` 分支）——
  新增 case 為 minor release，改名或移除既有 case、或改變 `rawBlockElement` 的 payload 形狀為 major
  release。不讀 oplog sidecar（呼叫端各自決定 sidecar 優先權，行為不變）。輸出對 macdoc 0.11.0 CLI 逐位元組相同
  （見 `Issue172ParagraphsOnlyReverseTests`，含 `--slot` 情境）。

### Fixed

- **typed 編輯不再讓未被編輯的段落遺失未建模的 `w:pPr` 子元素**（PsychQuant/ooxml-swift#168，
  PsychQuant/macdoc#156）。`updateCell`、`updateCellParagraph`、`insertParagraph` 等會觸發
  `markTypedDirty("word/document.xml")` 的 API，過去會讓 `w:kinsoku`、`w:snapToGrid` 等 typed model
  未建模的 pPr 子元素從**整份文件**的所有段落上消失，不只是被編輯的那個。`DocxReader.parseParagraphProperties`
  現在把這類子元素捕捉進新增的 `ParagraphProperties.rawChildren`（沿用 `Run.rawElements` 的「不認得就原樣保留」
  模式），`toXML()` 在既有 modeled 欄位之後、段落標記 `<w:rPr>` 之前原樣寫回。`w:sectPr`／`w:pPrChange`
  刻意排除在外（各自已有獨立處理，且直接搬進這個插入點會把位置敏感的元素放錯地方）——中段落分節屬性
  未被 reader 解析成 typed 欄位仍是既有、另外追蹤的缺口，本次不擴大範圍去修。見 `Issue168PPrRawChildrenTests`。

- **`DocxReader` 依 relationship 解析格式 part 與主 part**（PsychQuant/ooxml-swift#173）。styles／theme／fontTable／
  numbering 不再讀固定路徑，改依 `word/_rels/document.xml.rels` 的 relationship 解析實際 part，共用
  `importOfficial`（3.11.0）的 `ProfileXML.implicitPart(of:in:)` 正規化與重複／External／結尾斜線檢查，兩條讀取路徑
  對「哪一個 part 是 styles」終於一致。與 `importOfficial` 的差異：relationship 無法唯一解析、或指向套件內不存在的
  part 時，回退預設路徑而不是整份文件讀取失敗。解析出的內容仍存進 canonical key，writer「發布到預設路徑、改指
  relationship」的既有行為不變，因此讀到的內容與寫回的內容是同一份。主 part 依 `_rels/.rels` 的 officeDocument
  relationship 決定；無法唯一解析時回退 `word/document.xml`。**行為變更**：`_rels/.rels` 明確指向其他主 part
  時改為拒絕讀取，不再默默讀取可能過期的 `word/document.xml`。
- **`DocxReader` 對所有 part 一致解碼，typed model 與 tree 得到相同文字**（PsychQuant/ooxml-swift#171）。過去
  document.xml 的 typed model 依 XML 宣告解碼、tree 一律以 UTF-8 解碼；宣告與位元組不一致時兩者讀出不同文字，
  編輯後存檔會悄悄改變 Word 看到的**未編輯**文字。現在：位元組本身是合法 UTF-8 就原樣使用（沿用 3.11.0 對
  styles.xml 鎖住的政策）；否則依宣告真正轉碼（UTF-16 BE／LE、ISO-8859-1、Shift_JIS），其餘編碼拒絕。轉碼以純文字
  改寫宣告，不經過 XML parser，whitespace-only 的 run 不會遺失。typed model 由同一份轉碼後的 tree 建構，套用範圍
  涵蓋 document、numbering、settings、headers、footers、footnotes、endnotes、comments、docProps／core 與所有 rels。
  沒被碰過的 part 仍逐位元組保留。

## [3.11.0] - 2026-09-24

### Changed

- **格式 profile 匯入：依 relationship 讀 part、只收 UTF-8、缺少的預設值指名到欄位**（PsychQuant/macdoc#213、
  PsychQuant/macdoc#214、PsychQuant/macdoc#212）。三項都沒有新增或變更 `DocumentFormattingProfileError` 的 case，
  exhaustive `switch` 不受影響；改變的是 associated value 的字串與哪些範本會被拒絕，各項末尾列出。
  - **styles／theme／fontTable 依 relationship 解析實際 part**（PsychQuant/macdoc#213）。`importOfficial` 不再讀固定路徑，
    改讀 `word/_rels/document.xml.rels` 裡對應 relationship 指向的 part（沿用 3.10.0 的詞法正規化與同 Type 重複檢查），
    所以 Target 指向 `word/customStyles.xml` 之類非預設 part 的範本可以匯入，預設路徑上的過期 part 不會被讀到。
    沒有 styles relationship（含整個 rels part 不存在）丟 `missingRequiredFormatting("word/_rels/document.xml.rels 沒有 styles relationship")`；
    relationship 指向套件內不存在的 part 丟 `missingRequiredFormatting("<Type> relationship 的 Target「…」指向不存在的 part …")`；
    `TargetMode="External"` 丟 `invalidSnapshot`。theme 與 fontTable 沒有 relationship 時視為不存在，即使預設路徑上有
    孤立的 part 也不讀（樣式仍引用 theme 字型時照舊以 `theme used by styles` 拒絕）。numbering 只用來決定是否拒絕、
    不進快照，所以 relationship 指向的 part 與預設的 `word/numbering.xml` 都檢查，任何一個有編號定義就拒絕；numbering
    relationship 同樣套用重複、結尾斜線與 External 檢查。主 part 仍固定為 `word/document.xml`（不讀 `_rels/.rels`）。
    **套用與寫出**：writer 一律把格式 part 發布到預設路徑，並把同 Type 的每一筆 relationship 改指向它（3.10.0 的決策），
    寫出的套件本身一致；但既有文件的格式狀態由 `DocxReader` 從固定路徑讀入，relationship 指向非預設 part 的文件在套用
    profile 或 typed style 編輯後，會以預設路徑上的內容（或空白）為準，原本的 part 變成孤立 part。這是一般讀取器的
    既有限制，本版未改。**相容性**：過去能匯入、現在會被拒絕的範本——沒有 styles relationship（包括只放
    `word/styles.xml`、`word/document.xml` 而沒有 `word/_rels/document.xml.rels` 的最小合成套件，下游測試常這樣建範本；
    這類 fixture 要補上 rels，theme 也要有對應的 relationship 才會被讀到）；formatting
    relationship 指向不存在的 part 或 External；theme 只以孤立 part 存在而樣式引用 theme 字型；非預設路徑的 numbering
    part 有編號定義。relationship 指向非預設 part 的範本，現在讀到的是那個 part，不再是預設路徑上的 part。
  - **格式 profile 路徑只收 UTF-8**（PsychQuant/macdoc#214）。`importOfficial` 讀的每個 part（rels、numbering、styles、
    document、theme、fontTable），以及快照 decode 與套用時的 XML payload，都必須是合法的 UTF-8（可帶 UTF-8 BOM、
    不含 NUL），而且 XML 宣告沒有 `encoding` 或宣告為 `UTF-8`（不分大小寫）。宣告其他編碼（`ISO-8859-1`、
    `Shift_JIS`、`UTF-16`…）、位元組不是合法 UTF-8，或宣告不符合 XML 1.0 的 `XMLDecl` 文法（缺 `version`、名稱不是
    `version`／`encoding`／`standalone` 或順序不對、重複、pseudo-attribute 之間沒有空白、值不合文法）時丟
    `invalidSnapshot`，訊息指出是哪個 part、宣告了什麼。宣告不在最前面（在註解或其他 PI 之後）、出現第二個宣告，或寫成
    `<?XML` 也拒絕——tree reader 會把這些當一般 prolog 略過。宣告前的空白不是 XML 1.0 允許的寫法，但 tree reader 容忍，
    這裡也容忍並照樣檢查其後的宣告。以前這些位元組一律當成 UTF-8 存進快照（不合法的位元組變成 U+FFFD），與 Word 依宣告解碼看到的文字
    可能不同。UTF-16 維持 3.10.0 的拒絕（不擴充字元集），訊息由 `malformed XML` 改為指名編碼。3.9.0 起匯入寫出的
    快照一律宣告 `UTF-8`，既有快照不受影響。一般的 `DocxReader` 行為不變，現況已用測試鎖住並寫進註解：
    `word/styles.xml` 的位元組只要是合法 UTF-8 就以 UTF-8 解碼、不看宣告；`word/document.xml` 則不一致——typed model
    由 `XMLDocument(data:)` 建立、依宣告解碼，lossless tree 以 UTF-8 解碼，未編輯的存檔逐位元組保留，編輯後的存檔把
    宣告改寫成 `UTF-8` 而保留原位元組，Word 看到的未編輯文字因此改變。後者是鎖住的現況，不是認可的行為。
    **相容性**：UTF-16 範本的 `invalidSnapshot` 訊息改變；任一 part 宣告非 UTF-8 編碼或含不合法 UTF-8 位元組的範本，
    過去能匯入，現在會被拒絕。
  - **缺少的 docDefaults 欄位指名到欄位並附修法**（PsychQuant/macdoc#212）。範本仍須明確寫出預設字級與段落預設值，
    本 library 不代為補上 Word 的隱含預設值。`missingRequiredFormatting` 的內容由籠統的
    `docDefaults/rPrDefault/sz and pPrDefault` 改為實際缺少的欄位：`docDefaults/rPrDefault/rPr/sz`、
    `docDefaults/pPrDefault`，兩者都缺時以 `, ` 串接；空的 `<w:pPrDefault/>` 照舊接受（`90_template_ja.docx` 只缺字級）。
    `errorDescription` 附上修法：在 Word 的「字型」或「段落」對話框按「設為預設值」並只套用到這份範本後存檔，或直接
    寫入對應的 XML。字級存在但不是正整數時改丟 `invalidSnapshot`。`unsupportedNumbering` 的說明改為指出觸發條件
    （numbering 定義或非零 numId）、第一版整份拒絕，以及可改用不含編號的範本或 `inherit`。**相容性**：比對
    `missingRequiredFormatting("docDefaults/rPrDefault/sz and pPrDefault")` 字串的呼叫端要改比對新的欄位字串；字級無效
    改丟 `invalidSnapshot`；`unsupportedNumbering` 的 `errorDescription` 文字改變。

## [3.10.0] - 2026-09-24

### Changed

- **文件格式 profile、設定檔與表格 cell 段落的一批後續修正**（PsychQuant/macdoc#195、PsychQuant/macdoc#196、
  PsychQuant/macdoc#194、PsychQuant/macdoc#204、PsychQuant/macdoc#156）。
  - **`canonicalWordTree` 只在 root 宣告一次 `xmlns:w`**（PsychQuant/macdoc#195）。`word/styles.xml` 的每個元素先前都各自
    帶一份 `xmlns:w` 宣告，每次開檔再 typed edit 會讓宣告數隨輪數複合成長；別名／未知 namespace 的決議邏輯與
    `DocxReader` 替 detached `docDefaults` clone 補上 root 宣告的既有行為不變。
  - **OPC relationship Target 改為純詞法正規化，重複 relationship 一律 fail closed**（PsychQuant/macdoc#196）。
    `styles.xml`、`./styles.xml`、`/word/styles.xml`、`../word/styles.xml` 視為同一個 part；percent-escape 只解碼
    RFC 3986 unreserved 字元（`%73tyles.xml` 即 `styles.xml`），其餘 escape（`%2F`、`%5C`、`%25`…）一律保留並把 hex
    轉為大寫，所以 `a%252Fb.xml` 與 `a%2Fb.xml` 是不同 part；移除結尾的 `.`／`..` 會留下結尾斜線（`styles.xml/.` 是
    `/word/styles.xml/`，不是 part `styles.xml`），空 segment 保留，大小寫不摺疊。不再使用會查主機檔案系統的
    `NSString.standardizingPath`（它把 `/private/tmp` 與 `/tmp` 當成同一個 part）。main part 的 styles／theme／fontTable
    同一 Type 指向不同 part 時丟新的 `DocumentFormattingProfileError.duplicateRelationship`，Target 解析成以 `/` 結尾的
    路徑（不是 OPC part 名稱）時丟新的 `invalidRelationshipTarget`：`importOfficial`、
    `applyFormattingProfile`（任何變更之前）都會檢查，兩個 writer 則共用一道寫入前檢查。**寫入端的決策**：本 library
    保留它沒碰的內容——既不發布格式 part、也不改寫 `word/_rels/document.xml.rels` 的存檔（例如只改本文）照原樣保留
    既有的畸形 relationship，不拒絕；只要會發布格式 part（套用 profile、typed style／theme／font 編輯）或改寫
    relationships（typed relationship 變動、本 session 以 op 修改過的 relationship tree、Target 修復），就在寫任何 part
    之前檢查，拒絕時來源 archive 與既有目的檔都不變；兩個 writer 都依自己實際發布的 rels 判斷（carried bytes 視為
    未改寫）。Target 修復會把同 Type 的每一筆等價註冊都改指向發布的 part（保留每筆註冊與 Id，不去重），修復後的最終
    集合寫入前再驗一次。`importOfficial`、快照 decode、套用與寫出時讀的 relationship XML 都與 `DocxReader` 一致拒絕
    DOCTYPE。section 快照接受 ECMA-376 的 `sectPr/type` 與 `pgSz/@code`（真實範本 `90_template_ja.docx` 的最終
    section 兩者都有）。另補上 UTF-16 四種 BOM／位元組序、BOM 與編碼宣告不一致、四軸 `rFonts` 字型中立的回歸矩陣。
  - **匯入上限、權限與快照維護**（PsychQuant/macdoc#194）。`importOfficial` 的 4 MiB 上限改以實際解壓出的位元組計算
    （ZIP metadata 謊報大小也擋得住）。`DocumentProfileStore` 的 profiles 目錄為 0700，快照與 `config.json` 一律 0600、
    不受 umask 影響；快照維持不覆寫既有檔名（含 symlink）。`resolve` 找不到快照檔時丟新的
    `DocumentProfileStoreError.snapshotFileMissing`，且在設定檔鎖內讀參照與快照，不會與快照清理競爭。設定目錄不可寫
    時不取鎖直接讀——這只是 best effort、不保證無競爭，快照消失時會重讀參照並重試一次。新增
    `garbageCollectOfficialSnapshots(dryRun:)`，只列出／刪除未被目前 `officialSnapshot` 參照的 `profiles/official-*.json`。信任邊界為單一使用者的 `~/.config`，不是多租戶環境。
  - **`config.json` 跨程序鎖**（PsychQuant/macdoc#204）。`DocumentProfileStore` 的寫入（`setDefaultProfile`、
    `importOfficial`、快照清理）與 pdf-to-latex-swift 的 `AIConfig.save` 採用同一套協定：`<config>.lock`、
    `flock(LOCK_EX|LOCK_NB)` 只在競爭（EWOULDBLOCK／EAGAIN）時每 50 ms 輪詢、EINTR 立即重試，其他 errno 立即丟出，
    5 秒預算以單調時鐘計、逾時丟新的 `DocumentProfileStoreError.configLockTimeout`；鎖檔 `fchmod` 失敗時帶 errno 丟出。
    鎖涵蓋整段 read → merge → 原子寫入，鎖檔 0600 且永不刪除。兩邊實作必須保持一致；另以 perl 的 `flock` 在獨立程序
    持鎖驗證跨程序互斥。
  - **表格 cell 段落級定址**（PsychQuant/macdoc#156）。新增 `WordDocument.cellParagraphTexts(tableIndex:row:col:)` 與
    `updateCellParagraph(tableIndex:row:col:paragraphIndex:text:)`：只改寫 cell 內指定的段落，沿用原第一個 run 的
    格式，段落中 typed model 認得的 pPr 與同格其他段落不動；座標在任何寫入前檢查。多段落 cell 不再只能整格覆寫或全域
    取代。未建模的 pPr 子元素（如 `w:kinsoku`）在 typed 寫入時會從整份文件消失，屬既有限制，見 #168。
  - **相容性（對 exhaustive `switch` 是 source-breaking）**：`DocumentFormattingProfileError` 新增 `duplicateRelationship`
    與 `invalidRelationshipTarget`，`DocumentProfileStoreError` 新增 `snapshotFileMissing` 與 `configLockTimeout`；
    對這兩個 enum 做 exhaustive `switch`
    （沒有 `default`）的呼叫端會編譯失敗，必須補上新 case。`DocumentProfileStoreError` 改為 `Equatable`。
    `importOfficial` 現在會拒絕 `word/_rels/document.xml.rels` 格式錯誤、含 DOCTYPE 或含重複 implicit relationship 的範本；
    會發布格式 part 或改寫 relationships 的存檔也會拒絕這類畸形套件。

## [3.9.0] - 2026-09-24

### Added

- **文件格式 profile：安全的範本格式快照與明確的繼承模式**（#158；PsychQuant/macdoc#185）。
  - `DocumentFormattingProfile` 有兩種 `Kind`：`inherit` 沿用文件本身的格式；`official` 套用從官方範本匯入的快照
    （`importOfficial(from:)`）。
  - 快照只收 styles、section、theme、fonts 四類 XML，匯入時經允許清單與 namespace-aware 驗證。
  - 帶 `schemaVersion`，原範本只讀不寫。
  - 不支援的 styles 編碼在 XML 解析之前就拒絕。
  - v1 明確拒絕帶實際 numbering 的範本。
- **`WordDocument.applyFormattingProfile(_:)`**：須明確指定 `DocumentFormattingContext`（`newDocument` / `existingDocument`），
  不會隱式讀取使用者設定。
  - 一般 writer 與 authoring writer 都同步持久狀態，保留目標文件的 styles、頁首頁尾與 UTF-16 附屬 part。
  - `ScriptPipelineExecute` 在驗證與發布之前套用 profile。
- **`effectiveThemeData()`**：讀取端與 writer 共用同一個有效 theme 來源。套用 profile 之後再做 theme、typed 或 carry 修改，
  都不會被舊 theme 蓋掉。
- **`DocumentProfileStore`**：以明確的 `configURL` 保存預設 profile 與 official 快照，供 macdoc CLI 與 che-word-mcp 共用。
  `resolve` 以呼叫端明確指定者優先；既有文件沒有指定時回傳 `nil`、不讀設定檔；只有新文件才退回設定檔的預設 profile。
  `importOfficial(from:)` 先寫出完整的新快照檔、再更新參照，不改使用者的預設選擇。
- 繁體中文字型序列化為 `DFKai-SB`；Mac Word 實際匯出確認顯示為標楷體。

### Fixed

- **raw-channel slot 填入空白段落時，run 繼承段落標記的 rPr**（PsychQuant/macdoc#199）。官方表單的待填欄位通常是只有
  `<w:pPr>`、沒有任何 run 的段落；先前坍縮出來的 run 沒有 `<w:rPr>`，Word 因此套用 docDefaults，填入的文字落在
  新細明體／Times New Roman，而不是表單的標楷體。現在段落裡一個 run 都沒有時，改用段落標記的 `<w:pPr><w:rPr>`，
  與 Word 在空段落打字的行為一致；已有 run 的段落維持「文字最長的 run」規則。段落標記的 `w:ins`／`w:del`／
  `w:moveFrom`／`w:moveTo` 與 `w:rPrChange` 描述的是段落標記本身，不會複製到 run 上。

## [3.8.0] - 2026-09-23

### Added

- **Op-level slot 支援多 run 段落**（#131 in PsychQuant/macdoc, PR #92）。3.7.0 只接受最後一次 `setRuns` 恰好一個 run
  的段落；把多 run 段落指定為 slot 會拋 `TranscodeError.slotDesignationFailure`（reason 含 `needs a single-run setRuns`），
  而真實範本（90_template_ja 的題名與本文）的格式化段落幾乎都是多 run。現在 slot 預設值是最後一次 `setRuns` 各 run 文字
  依序串接的結果；以預設值執行時 run 的切分原封不動，重建結果仍 byte-equal。呼叫端給了不同文字時，每個 run 與其格式欄位
  都保留，新文字放進一個 carrier run、其餘 run 的文字清空；新文字首尾有 XML 空白時 carrier 加上 `xml:space="preserve"`。
  所有 run 文字皆空的段落仍然拋 `slotDesignationFailure`。**限制**：carrier 固定是第一個文字不全為空白的 run（沒有就取第一個
  非空 run，再沒有就取第一個 run），替換後的文字一律套用它的格式，呼叫端無法指定別的 run。

### Fixed

- **`bold` / `italic` / `strikethrough` / `noProof` 分得出「沒寫」「開」「明確關」三種狀態**（#115；PsychQuant/macdoc#173、#174）。
  過去這四個 on/off 屬性只有一個 `Bool`：`<w:b w:val="0"/>` 讀進來是 true，於是任何觸發 typed 重寫的存檔，都會把**沒被動到的**
  run 改成粗體；反過來，`RunProperties()` patch 裡的 `bold = false` 在 `merge` 時被當成「沒寫」，無法取消既有粗體。現在：
  - reader 依 ST_OnOff 解析 `w:val`：`0` / `false` / `off` 為關，省略或 `1` / `true` / `on` 為開。非標準的 `no` **維持 3.7.0 的讀法（關）**；
    其他無法辨識的值與過去一樣讀成開。
  - writer 對明確關輸出 `<w:b w:val="0"/>`，不再塌成缺席或裸 `<w:b/>`；`merge`、`rPrChange` 的 previous format、tree-backed append
    與 run payload 這四條平行路徑都保留明確關。`merge` 同理區分底線：patch 明確賦值 `underline = nil` 會移除既有底線，沒賦值則不動。
    reader 只在認得的樣式與明確的 `w:val="none"` 時才設定底線；`UnderlineType` 沒有的 ST_Underline 值（`wavyDouble`、
    `dottedHeavy` 等）與 3.7.0 一樣維持未指定——若也當成明確指定，編輯過的段落會把它寫成 `w:val="none"`，連樣式帶來的底線一起取消。
  - 同一套解析也用於 `styles.xml` 裡樣式的 `rPr`：樣式的 `<w:b w:val="0"/>` 過去同樣讀成粗體，樣式經 typed 重寫（例如 `updateStyle`）後變成 `<w:b/>`；現在一併修正。
  - `rPr`、`t` 與上述四個元素改以 namespace URI 辨識，不再只認字面的 `w:` 前綴。以前別的前綴（例如 `x:` 綁到 WordprocessingML）
    的 run，其 `rPr` 與文字會**靜默消失**——typed 查找找不到，raw 保留又依 local name 把它們當成已處理而跳過。`rPr` 內其他子元素
    （`sz`、`color`、`rFonts` 等）仍只認 `w:`，這個既有不對稱不在本次範圍。
- **追蹤修訂的 `rPrChange` 改用與 run 相同的 `rPr` 輸出**。舊版另寫了一套只含粗體、斜體、底線、顏色、字級、字型六項的輸出，
  其餘屬性（樣式、四軸字型、刪除線、highlight、上下標、字距、語言等）在「修改前格式」裡一律消失；字級還被多乘一次 2
  （`fontSize` 本來就是半點），12pt 記成 24pt。現在修改前格式是完整的 `rPr`，字級正確。
- **`ScriptExporter.quote()` 正確跳脫 CRLF**（#131 in PsychQuant/macdoc, PR #92）。Swift 把 `"\r\n"` 視為單一
  `Character`，它既不等於 `"\r"` 也不等於 `"\n"`，所以舊版逐 `Character` 的 `switch` 把 CR LF 原樣寫進字串字面值：slot
  預設值或段落文字含 CRLF 時，匯出的腳本會在字面值中間斷行。現在逐 Unicode scalar 跳脫，CR 與 LF 各自輸出為 `\r`、`\n`。
  同一個原因也讓 3.7.0 的 op-level slot 在新文字以 CRLF 開頭或結尾時漏加 `xml:space="preserve"`；邊界空白判定同樣改為逐
  scalar 檢查。

### Changed

- **對這四個屬性賦值 `false` 現在是「明確關」**。公開介面仍是 `Bool`，初始化參數預設由 `false` 改為 `nil`（既有呼叫點照常編譯），
  但 `props.bold = false` 這類賦值會讓 writer 輸出 `<w:b w:val="0"/>`，過去則什麼都不輸出。沒有套樣式的段落裡兩者顯示相同；
  段落樣式本身是粗體時（例如 Heading），明確關會蓋過樣式——這正是本次要修的語意，但依賴 byte-level 輸出比對的下游會看到差異
  （例如 `tex-to-docx-swift` 對每個 run 都寫 `props.bold = bold`）。要表達「不指定」，請不要賦值。
  `underline` 同理：賦值 `nil` 是明確移除，輸出 `<w:u w:val="none"/>`（例如 `md-to-word-swift` 在 `</u>` 後以
  `props.underline = base.underline` 還原，`base` 沒有底線時就會輸出它）。
- `RunProperties` 的 synthesized `Equatable` 會一併比較「是否明確指定」：Bool 值相同、但一方明確關一方沒寫的兩個實例不再相等。
- `RunPayload` 新增 `strikethrough`、`noProof` 兩個 optional 欄位；舊的 JSONL log 缺這兩個 key 時解碼為 `nil`。


## [3.7.0] - 2026-09-08

### Fixed

- **`PackageInspector` 改用 `XMLParser` 掃描，不再用屬性 regex**（#137 + #138 一次改寫；cluster PR #141）。舊版用四條
  `NSRegularExpression` 抓 `Id` / `Type` / `*:embed|link|id` 的**字面值**，於是 (a) `Id="rId&#54;"` 在 inspector 是
  `rId&#54;`、在 `DocxReader`（NSXML）是 `rId6`，任何把兩邊放一起比的 consumer 都會誤判（#137）；(b) 註解剝除的
  `<!--.*?-->` 對未閉合 `<!--` 二次退化，2 KB 的 .docx 就能讓呼叫端卡 35–60 s（#138）。現在：
  - **屬性值由 parser 交付**——實體解析與屬性空白正規化（字面 TAB/CR/LF → 空格、CRLF 先折成一個 LF 再變一個空格；`&#13;`
    這類字元參照則保留原字元）都是 libxml2 的事，不是本 library 自己實作的。`ImageRelationshipRef.id` 因此定義上等於
    reader 讀到的字串（verify 以 14 種寫法對真實 `DocxReader` 管線端到端比對，14/14 一致）。**引用側同樣解碼**，
    `r:embed="rId&#x36;"` 對 `Id="rId6"` 的宣告不再誤報孤兒。
  - **元素比 local name、屬性比精確名**——`local-name()='Relationship'` 與 `attribute(forName: "Id")`，就是 `DocxReader`
    的兩個查找。`xmlns:Id` / `r:Id` / `p:Type` 不是那個屬性（第一版 verify 抓到 local-name 比對讓 `Id` 與 `r:Id` 並存時答案
    由字典迭代順序決定）。
  - **註解與 CDATA 是結構不是文字**：多行註解裡的 `<Relationship>` 不再被算成宣告，CDATA 裡的 `<Relationship>` 與字面
    `<!--` 也不再影響判定。反方向同樣改變：CDATA 裡的**引用**（`<![CDATA[<a:blip r:embed="rId4"/>]]>`）3.6.4 會算、3.7.0
    不算——那本來就是文字。
  - **線性位元組預檢 + 上限**（#138 的 Expected 第二條）：換掉 regex 只是把二次退化搬進 libxml2——註解裡的 `--`（XML 1.0
    本就禁止）會走它的錯誤回復路徑，仍是 O(N²)（verify 實測 4.6 KB 的 .docx → 82 s）；單一元素的屬性數也是二次（實測 32k
    屬性 0.3 s、加倍 ×3.5）。所以每個 part 進 parser 前先過一次線性掃描：註解內含 `--`、未閉合的註解或 CDATA、單一 start tag
    超過 `maxAttributesPerElement`（4096）個屬性 → 該 part 直接歸入 `unparsableParts`，不進 parser。剩下的是 libxml2 對同一份
    位元組本來的成本——包括它的 namespace 簿記，在**每個元素的 `xmlns` 宣告數**這一軸超線性（verify R3 實測 4 MB 的 .docx
    200 元素 × 4000 xmlns → inspector 27 s、reader 63 s；R3 另一次量到 78 s，機器負載不同）；這一軸與 package 大小一樣沒有上限，兩者都是 #130。
  - **DTD 政策單一來源**：沿用 `DocxReader.rejectDTD`（位元組級 `<!DOCTYPE` 即拒），與 reader 對同一份位元組的處置相同；不再
    自己維護一套 delegate 級的宣告攔截（那一版對空值實體、外部實體宣告與外部子集會放行）。實體展開炸彈因此根本進不了
    parser；外部實體另明寫 `shouldResolveExternalEntities = false`。
  - **拒絕一個 part 的理由是封閉列舉，且 inspector 對 namespace 比 reader 寬鬆——這是刻意的**（verify R2/R3）：R2 那版寫
    「reader 拒絕的 inspector 也拒絕」並宣稱開 namespace 處理就讓未宣告前綴成為解析錯誤；verify R3 四個 lens 證明那是假的
    （libxml2 SAX 只記錄 `nsWellFormed`、`XMLParser.parse()` 不看它；守門測試把 `<zz:x/>` 放在根元素之後、因 extra content
    誤過；把整個修法 revert 掉測試照綠），DA 更證明 `XMLDocument` 與 `XMLParser` 在 **12 類** namespace 錯誤上分歧、端到端
    10 種封裝 reader 打不開而 inspector 報一致。逐類補齊等於在 delegate 裡重寫 libxml2 的 namespace 層——正是本 cluster 從
    consumer 端拆掉的反模式。所以 3.7.0 的立場改為：**拒絕的理由只有四類**（DTD、線性預檢擋下的位元組、`XMLParser` 解析
    失敗、元素或屬性用了 parser 沒回報宣告的前綴——沒宣告、或 `xmlns:zz=""` 綁空 URI（libxml2 對它不回報 mapping，那是
    parser 的回報不是我們的規則）；真實 writer 唯一會產生的那一類，掃描器自己判、`abortParsing`；測試改用真實
    `DocxReader.read` 為 oracle）；其餘 namespace 錯誤（QName 兩個冒號／尾隨冒號、預設 namespace 下的前導冒號、前綴綁不合法
    URI、`xml` 綁錯 URI、展開後屬性重複）**明寫不模擬**，並以測試逐一釘住這條邊界（DA 的十種形狀：reader 拒；inspector 對
    綁空 URI 的兩種拒、其餘八種收，報告的宣告與引用仍精確）。**`isConsistent` 是關於關係的陳述，不是「reader 開得起來」**——reader 自己也只對 document / header /
    footer / footnotes / endnotes / comments 及其 rels 走 `XMLDocument`，chart / settings 走寬鬆的 tree reader，根本沒有
    單一謂詞可對齊。**不是合法 UTF-8**
    的 part 拒絕（UTF-16 BOM、任何壞位元組；含 NUL 的位元組串是合法 UTF-8 但不是合法 XML 1.0，同樣拒；UTF-8 BOM 接受）——這比 reader **嚴**：reader 對壞位元組以 U+FFFD 代換後
    繼續，但含壞位元組的 id 在兩邊不可能是同一個字串，拒絕是唯一誠實的答案；巢狀超過 1024 層拒絕——鏡射 `XmlTreeReader` 的
    上限，**且與它同法計數（自閉合元素也算一層）**（每層一個 `xmlns` 的深巢狀在 libxml2 是二次的：13.8 MB → 31 s，reader
    15 ms 就拒）。反方向（reader 開得起來、inspector 拒）在四處是**刻意**的：屬性數上限、註解含 `--`、非合法 UTF-8
    （reader 的 rels 路徑是 `XMLDocument`，連 UTF-16 都收）、以及掃描範圍內 reader 不解析或不會到達的 part（未引用的 header、有 rels 的
    chart）裡的未宣告前綴——規則對每個掃到的 part 一律套用、不依 part 路由；那是成本上限與確定性規則，不是對齊。
  - **引用要在 relationships namespace 裡**：`fake:embed="rId4"`（`fake` 綁到別的 namespace）不是引用、不能滿足宣告；前綴任意
    但綁到 transitional 或 strict 的 relationships namespace 才算。`bodyDrawingCount` 同樣改依 namespace 判 `w:drawing`。
  - **封裝用 reader 自己的路徑解壓，part 從檔案系統讀回**（verify R3）：R2 那版用 `lowercased()` 建大小寫不敏感索引、同名
    第一個勝出——但檔案系統依**名字**選、索引依**封裝順序**選（`WORD/DOCUMENT.XML` 在前、`word/document.xml` 在後時，index
    看前者、reader 讀後者，3.6.4 會報的孤兒 3.7.0-rc 反而報一致），而且 `lowercased()` 不是檔案系統的 case folding（APFS 把
    U+017F 長 s 摺成 `s`，Swift 不會）、也不會收合 `word/_rels/./x.rels` 的 `.`。用程式碼模擬檔案系統，和下游用 regex 模擬
    libxml2 是同一個坑。現在 `imageConsistencyReport` 呼叫 `ZipHelper.unzip`（reader 的同一個函式、同一個暫存位置），每個
    rels 都以 OPC 位址 `<dir>/_rels/<name>.rels` **組字串交給檔案系統查**（reader 就是這樣找每一份 rels 的），所以檔案系統
    對名字做的任何事（摺大小寫、收合 `.`、拒絕第二個落在同一檔案上的 entry）對兩邊都一樣。列出的名字**剩下的所有問題**（是不是
    document、是不是 `<x>.xml`、上層是不是 `_rels`、是不是 `<x>.rels`）一律用**檔案 identity**（組出候選名、比 device+inode）
    回答，不再有任何 `lowercased()` / `caseInsensitiveCompare`（verify R4 抓到 rc3 殘留三處字串摺疊：缺 part 的 rels 用後綴比對、
    document 去重用 `caseInsensitiveCompare`、頂層拼法）。**掃描範圍回到 92befb9 的契約**：document 一定掃；其餘 `word/**/*.xml`
    **只在它的 rels 至少宣告一條關係時**才讀（rc3 把所有 `.xml` 都讀了，rc4 只看「有沒有 rels」，一個 reader 根本不開的壞 XML
  配一份空 rels 就能讓可讀封裝報不一致——verify R4 B2、R5 L4）；不讀的理由是「它不宣告任何關係、沒有東西要對帳」，不是
  「reader 不讀它」——reader 讀的是被引用的 header/footer，與有沒有 rels 無關。`word/` 下每一份 owner 是 `.xml` 的 rels（`<name>.xml.rels`，`<name>` 非空——光禿的 `_rels/.xml.rels` 沒有 owner，不讀不報，#146）仍全部對帳、reader 讀不讀它都一樣，讀不到就是無定論；
  owner 不是 `.xml` 的 rels（`vmlDrawing1.vml.rels`）不對帳，見 #144；
    rels 存在但 part 缺席 → 宣告視為孤兒（3.6.x 判定）。**解壓失敗的封裝（同名或僅大小寫不同的重複 entry、逃逸路徑、壞成員、
    含 symbolic-link entry）、沒有 `word/document.xml` 的封裝、解壓後目錄列舉或 stat 失敗、或無法建立檔案 identity，改為拋 `WordError.invalidDocx`**——reader 對
    這些是 `NSCocoaError 516`／「找不到 word/document.xml」，開不了的封裝沒有一致性可言，回一份報告就是「無定論＝一致」的靜音
    開關。`ZipHelper.unzip`（reader 與 inspector 共用）**拒絕含 symbolic-link entry 的封裝**：解出來的連結會被之後的每次讀取跟隨，
    `word/alias.xml → document.xml` 會變成第二份 document（真實語料 0/740）。新增 `imageConsistencyReport(ofPackageAt:)` 給已在
    磁碟上的封裝（與 `of:` 一樣讀進記憶體、寫一份私有副本再解壓，只省掉呼叫端自己讀檔）。
  - **「讀不到」與「沒有」分開，且讀不到＝不一致；宣告兩次＝不一致**：present 但被預檢拒絕或 XML 解析失敗的 part 進 `unparsableParts`：讀不到的 `.rels`
    不貢獻任何宣告（解析錯誤前收到的 prefix 不是清單）；讀不到的**內容 part** 則保留其 rels 的宣告在清單裡、但不貢獻引用、也不對它判孤兒
    （未知不等於缺席）——兩者都不產生孤兒，但 **`isConsistent` 為假**。第一版 verify 證明
    「無定論 = 通過」是攻擊者可控的靜音開關：在 `word/charts/chart1.xml` 尾端加一個 `<` 就能把真孤兒藏掉。`.rels` 存在但
    part 缺席則維持 3.6.x 的判定（關係無人引用 → 孤兒），因為那是可知的。
- **`RelationshipsOverlay.merge` 不再 `fatalError`**（#139）。`Dictionary(uniqueKeysWithValues:)` 對重複 relationship id
  直接 trap，而那些 id 來自磁碟上的檔案：一份 `word/_rels/document.xml.rels` 宣告兩次 `rId5`（或 `rId5` 與 `rId&#53;`，
  reader 解碼後同號）就能讓整個 process 以 SIGTRAP 結束——下游實測是一個 MCP server 連同所有開啟中文件的未存編輯一起消失。
  merge 兩個 pass 都改 first-wins、永不 trap；**裁決移到 `DocxWriter.writeDocumentRelationships`**：序列化前偵測重複 id
  並拋 `WordError.invalidDocx`——typed model 自身重複、與 writer 固定槽 `rId1`–`rId4` 相撞（#140）、或**原始 rels 本來就宣告
  兩次**（first-wins 會靜默丟一條並「成功」存檔）三種都拒（訊息依成因分句：model 自己帶了兩次是文件的問題；與固定槽相撞則明說文件是好的、是 writer 還不會重編號——#140；兩種成因不互斥，同一個 id 兩者都成立時兩句都印）。原始 rels 的重複用 inspector 的解碼掃描判定（`rId9` 與
  `rId&#57;` 是同一個），且**原始 rels 讀不到、或其 id 的原始寫法 ≠ 解碼後**（字元參照、空白正規化）也拒絕——merge 用的
  regex 索引的是原始文字，與 model 持有的解碼 id 是兩套視角，硬合會寫出重複或錯接的關係（regex 本身另立 #142）。
  **判斷「rels 存在」看檔案存在而非字串非空**（verify R3）：R2 那版以 `!originalRelsXML.isEmpty` 當閘，零長度的 rels 檔、或
  讀不成 UTF-8 的 rels 檔（`try? … ?? ""`）都會被當成「沒有 rels」而走 scratch 路徑——那條路把 typed model 不管的每一條關係
  全丟掉。現在存在但讀不成 UTF-8 → 拒絕；存在但掃不出結構 → 拒絕。**regex 看不到的結構一律拒絕，由 parser 事件判定而非
  regex**（verify R4：rc3 的 regex 對合法 PI 假陽性、對非 ASCII 前綴假陰性）：原始 rels 含 XML 註解、CDATA、processing
  instruction、或任何帶 namespace 前綴的元素（3.6.4 會把註解裡 regex 看得見的假宣告當成活的寫進去，或把前綴元素整條丟掉；
  真實語料 738 份 rels 零命中這四類）。id 清單不一致時**逐 id 診斷成因**（單引號、`=` 旁空白、非自閉合、字元參照／空白、
  以及「text scan 看得到、parser 看不到」），不再列一串可能原因。觸發面比 issue 原文寬：`writeDocumentRelationships` 選 overlay
  的條件是 `archiveTempDir != nil`，**與 `overlayMode` 旗標無關**，所以 `writeData` 對「從磁碟讀入的文件」也走這條路。

### Added

- `ImageConsistencyReport` 新增三個欄位（加法，既有 consumer 不受影響）：
  - `declaredImageRelationshipRefs` — 每個 part 宣告的**全部** image relationship（宣告順序，id 已解碼；同一 id 宣告兩次就出現
    兩次，與 `imageRelationshipCount` 同一母體）。media 檔缺失或 external target 的 relationship 永遠進不了
    `WordDocument.images`，consumer 要把清單與封裝對帳就需要這個。
  - `duplicateRelationshipRefs` — 同一 part 內宣告 ≥2 次的 id（任何 type，每個 id 一次）。OPC 禁止，且 writer 會拒絕序列化。
  - `unparsableParts` — 被預檢拒絕或解析失敗的 package 路徑（`.rels` 或 part，各以自己的路徑具名；已排序）。
  - `PackageInspector.maxAttributesPerElement`、`PackageInspector.maxElementDepth`、`ImageConsistencyReport` 的 public memberwise init。
  - `PackageInspector.imageConsistencyReport(ofPackageAt:)`——對磁碟上的封裝檢查；與 `of:` 相同路徑（讀進記憶體、預掃、寫一份 owner-only 私有副本再解壓），只省掉呼叫端自己讀檔，峰值磁碟不變。
  - `ZipHelper.unzip(data:)`（位元組已在手上時的公開入口）、`ZipHelper.readerNamespace`（`che-word-mcp`）與 `ZipHelper.inspectorNamespace`（`ooxml-swift-inspector`）——兩個解壓命名空間的具名常數。

### Changed

- `bodyDrawingCount` 數的是真正名為 `w:drawing` 的**元素**，不再是字串 `<w:drawing` 的出現次數：註解或 CDATA 裡的
  `<w:drawing/>`、`<w:drawingSuffix/>` 這類前綴誤命中，3.6.4 各算 1、3.7.0 算 0。語意變好，但是改變。它數的仍是**所有**
  drawing（圖表／文字方塊／SmartArt 也是 `<w:drawing>`），不可用它判斷封裝有沒有圖片。

### 升級注意

- **序列化的失敗集合擴大**：重複 relationship id 的文件從「trap 打死 process」變成拋 `WordError.invalidDocx`。**這個集合
  不只是「rels 宣告兩次」**：writer 把 `rId1`–`rId4` 寫死給 styles/settings/fontTable/numbering，所以任何 header / footer /
  image / hyperlink 佔用 `rId1`–`rId4` 的**合法** Word 文件也在裡面——verify 實測本 repo 自己的 golden fixture
  `multi-section-document.docx`、`field-trip.docx`、`image_vml.docx` 三份，3.6.4 全部 SIGTRAP、3.7.0 具名拒絕。根治是 #140
  （固定 part 的 id 走 allocator）。**scratch 路徑另有一種輸入從「成功」變「失敗」**：3.6.4 的 scratch writer 對同號 typed
  rel 不 trap、直接寫出一個 `rId1` 宣告兩次、違反 OPC 的封裝；3.7.0 拒絕它。
- **原始 rels 有九種合法寫法從「可存」變「拒存」**（verify R3/R4 逐一對照 3.6.4；這九種是逐一對照 3.6.4 確認的、不保證窮盡——verify R7 requirements 找到第十種：前綴屬性（`xmlns:Id`／`r:Id`／`data-Id`）排在真 `Id` 之前時，merge 的 text scan 曾把前者當成 `Id` 而拒存（真實語料 0／1092 份 rels 命中）；3.7.0 的 text scan（`RelationshipsOverlay`）逐屬性走訪、永不看進別的屬性值裡，與成因判定對「哪個屬性是 `Id`」同一定義（標籤名以空白／`/`／`>` 結束的 `<Relationship>` 起始標籤內——`<Relationship-2>` 兩側都不算——屬性名位置的 `Id`；text scan 只讀 `Id="…"` 這一種可讀形式，其他拼法視為「在但讀不到」而拒存；可選的 `TargetMode` 也一樣——單引號、`=` 旁空白的「在但讀不到」拒存、不再當成沒有，verify R10 DA N-DA10-1：一次合法編輯曾把外部連結靜默改成內部 part 路徑；用參照拼的 `TargetMode="Ex&#116;ernal"` 屬 #148）——這種形狀現在照常存檔（fix round 7／9）。tokenizer 與舊 regex 的差分（verify R9 requirements：80 萬次隨機查詢）有四類：(a) 別的屬性值裡的 `Id=`（舊讀到誘餌 → 新讀到真值）、(b) `<Relationship-2>`（舊當成 Relationship → 新不算）、(c) 屬性名前面是非名稱非空白字元如 `·Id`／`!Id`（舊讀到值 → 新回 nil，fail-closed；非合法 XML 名、reader 先拒，不可達）、(d) 值沒有收尾引號——值裡出現 `/>` 時標籤 regex（惰性到 `/>`）把屬性文字切在值中間。**舊側不是「讀到截斷值」**（verify R11 requirements N-R11-1 逐形狀實測）：必要屬性被切 → 整個標籤丟掉；可選／額外屬性被切 → 讀到完整但少一欄的 descriptor（`TargetMode` 被當成沒有——這正是本輪把它納入 gate 的理由）。新側一律回 nil、整個標籤不信任而拒存；四類都以 parser 為準：(a)(b)(c) 新結果與 parser 相同，(d) parser 讀得到完整的 `Target`、text scan 讀不到，所以是拒存而非讀對。(d) 的歷史另記：fix round 9 曾讓 tokenizer 回傳截斷的前綴——**fail-open，merge 寫出截斷的 `Target`、丟掉 `TargetMode`**，verify R9 logic／requirements 抓到、fix round 10 收掉）：
  `<Relationship …></Relationship>`（非自閉合）、單引號屬性值、`Id = "…"`（`=` 兩側有空白）、任何帶前綴的元素
  （`<pkg:Relationship>`、帶前綴的 root）、含 XML 註解、含 CDATA、含 processing instruction、**`Id="rId&#54;"`（id 用字元參照或 `&amp;` 這類實體參照
  ——#137 issue 本文舉的那個形狀）**、**`Id` 含會被屬性正規化改寫的空白（換行／tab）**。九種都是 well-formed XML、reader 開得起來，但**不全是合法 OPC**（`Id` 是 `xsd:ID`，合法與否看**解碼後**的值：第九種解碼後帶空白、`&amp;` 解成 `&`，都不是合法的 NCName；`&#54;` 這種解成合法字元的參照則仍是合法 id——拒絕的理由是 text scan 讀不到它，不是它不合法）；3.6.4 對前四種
  **靜默丟掉那條關係**後回報成功（只有 typed model 不管的關係會消失；model 持有的會從 model 重建），對 regex 看得見的註解、CDATA、PI 內的假宣告：
  **非 typed-managed 型**（theme、webSettings……）的**寫成真的**進輸出（實測 `rId98→theme/ghost.xml` 進了輸出），image 這類 typed-managed 型的則被 overlay
  當成刪除靜默丟掉——所以 3.6.4 寫出的不是「指向不存在 media 的 image 關係」，是幽靈的非 image 關係；後兩種 3.6.4 對 typed
  model 不管的關係（如 webSettings）不會丟，只在 model 也持有同一個 id 時才會寫出兩套視角。第九種精確地說是「會被 XML 屬性正規化改寫的空白」（換行、tab、CR）——普通的單一空格 parser 與 text scan 看到的
  一樣，不會被拒。3.7.0 具名拒絕：結構四類由 parser 事件判定、逐 id 說出成因（raw 的 `Id` 拼法——雙引號、單引號、`=` 旁空白都算——先解碼比對一次，字元或實體參照與正規化空白
  據此具名；單引號、`=` 旁空白、非自閉合另有各自的判定；`r:Id`／`xmlns:Id`／`data-Id` 這類屬性不是 `Id`、別的屬性值裡出現的 `Id="…"` 也不是——text scan 與成因判定同一定義（fix round 7 前 text scan 會把排在前面的前綴屬性當成 `Id`、fix round 9 前會讀到 `Target='x Id="HIJACK"'` 裡的 HIJACK，見上）；成因除拼法外也會指出「標籤裡另一個屬性（如 `Type`）是單引號或帶空白，text scan 整個標籤跳過」；訊息最多列 20 個 id；
  兩份清單等長但成員不同時訊息明說「同數、不同組」，不並列兩個相同的數字；成因判定的成本有明確上限（verify R7 codex R7-2／R7-3）：只讀 `<Relationship …>` 起始標籤裡、前面是空白的 `Id`（`data-Id`／`foo.Id`／`r:Id` 都不是），一次掃描；不含參照的拼法不動 parser（只做屬性空白正規化），含參照的拼法最多解碼 200 個、單一拼法超過 4 KB 不解碼，掃到前 20 個差異 id 都有拼法就停；成因最多 20 條、等多重集不同順序的 fallback 最多 20 對、訊息中的拼法最多顯示 120 個 scalar、渲染結果封頂 480 字（與下方錯誤訊息一段同一個上限）——verify R6 DA 抓到 R6 快照 `ba4ccbe` 對 N 個全字元參照 id 的 rels 是 O(N²)：lead 的 release probe 量到 400／800 個 = 1.0／3.9 s（DA 在自己的 APFS clone build 上量到 400／800／1600 個 = 12／50／202 s，環境不同、不可與前者串成一條曲線）；3.7.0 同一個 release probe 量到 400／800／1600／3200 個 = 13／21／39／70 ms（fix round 7 head；fix round 6 為 11／21／41／80），長度不等的兩份清單直接並列、不逐項錯配。這些文件要先用 Word 另存一次；
  merge 用的 regex 本身是 #142。
- **3.7.0 不擋的幾件事**（既有行為、v3.6.4 相同、不是本次的迴歸；verify R10 抓到，各開 issue 追蹤）：(1) merge 重寫 rels 時 `Type`／`Target`／`TargetMode` 的字元或實體參照會被**二次轉義**（`&amp;` → `&amp;amp;`，逐代累積、exit 0）——id 有 gate、這三欄沒有；真實語料 0／1025 走到（#148）。(2) 原始 rels 裡 **unmanaged 類型佔住 writer 的固定槽**（如 webSettings 佔 `rId3`）時，writer 自己的 fontTable relationship 不追加、靜默消失並留下孤兒 part（3／1025，#149）——升級注意那句「佔用 `rId1`–`rId4` 的合法文件會被具名拒絕」只涵蓋 typed model 認領的 id。(3) `XMLParser` 自己的錯誤文字逐字、多行、無上限進 `localizedDescription`（id 裡 9000 個 `&#1;` → 441 000 字，#150）——下方的跳脫只涵蓋 entry 名、relationship id 與姊妹屬性名。另兩件與 library 行為無關、但會誤導量測的：存檔的位元組數本來就不可重現（`docProps` 時間戳預設 `Date()`，加上 zip entry 未傳 `modificationDate`，#151），拿輸出大小當回歸 oracle 會偽陽性；測試套件自身每跑一次會在 reader 的暫存命名空間留下約 292 個目錄（測試沒有 `close()`，非 library 洩漏，#152）。
- **inspector 對開不了的封裝改為拋錯而非回報告**：解壓失敗（重複 entry、逃逸路徑、symbolic-link entry）、沒有
  `word/document.xml`、目錄列舉失敗 → `WordError.invalidDocx`。3.6.x 對前者回一份「一致」的報告。消費端把 throw 當拒絕即可
  （che-word-mcp 已如此）。**reader 同步變嚴五種 entry**：`DocxReader.read` 與 inspector 共用 `ZipHelper.unzip`，對「ZIPFoundation 會解壓成 symbolic link 的
  entry」、路徑含 `..` 成分、絕對路徑、空路徑或含 NUL 的 entry 一律先拒；解壓出的檔案一律 0600／目錄與解壓根目錄 0700（封裝自帶的 setuid／sticky／world-writable 位不再照搬；命名空間目錄以 `mkdir(0700)` 原子建立或得到 EEXIST，再以 `O_NOFOLLOW|O_DIRECTORY` 開成 fd、對 **fd** 做 `fstat` 驗 type／uid／mode（路徑不信任第二次：verify R7 codex R7-1 的「檢查後建立」race），UUID 子目錄用 `mkdirat` 建、cleanup 在建立前就 arm；私有副本用 `openat(O_CREAT|O_EXCL, 0600)` 原子建立、經 fd 寫入；symlink、檔案、他人的目錄一律拒（verify R6 security N2）。**威脅模型邊界（verify R8 security 實測）**：這些檢查擋得住預植或並行建立的異物、以及**不同的非 root uid**——前提是母暫存目錄是 per-user 0700（macOS 的 `NSTemporaryDirectory()`，忽略 `TMPDIR`，實測）或 sticky，那樣的 uid 改不了、換不掉我們的 0700 目錄；root 在任何模型之外；擋不住**同 uid** 的行程——解壓與之後的每次讀取都走路徑（ZIPFoundation 與 reader 只接受路徑，macOS 不解析 `/dev/fd/N/child`，實測），同 uid 隨時能把我們的目錄 rename 走再放 symlink（20 秒競態實測仍能導走少量解壓），但它本來就讀得到文件、也能換掉來源檔——這在模型之外，不是模型裡的洞；解壓出的項目在 walk 重設前帶封裝自己的 mode（0755／0644 取樣可見），全程位於我們的 0700 目錄內；權限重設的
  walk 中任何列舉或 stat 失敗都是錯誤、不是部分結果）。
- **inspector 判定收緊四處**（下列是消費端看得到的變更；Fixed 段「刻意比 reader 嚴的四處」是另一份、從 reader 對照的角度列的）：
  (1) **掃描範圍內**的 part 讀不到 → `isConsistent == false`（3.6.4 對非 well-formed 的 part 照樣給答案；含屬性數上限與註解含
  `--` 這兩種預檢拒絕；掃描範圍＝document ＋ 每個 rels 至少宣告一條帶 `Id` 的 `Relationship` 的 `.xml` part ＋ `word/` 下每一份 `<name>.xml.rels`，`<name>` 非空）；(2) CDATA 內的
  引用不再算引用；(3) 不是合法 UTF-8 的 part 視為讀不到（reader 會以 U+FFFD 代換後繼續）；(4) 掃描範圍內、reader 不解析或不會
  到達的 part（未引用的 header、有 rels 的 chart）裡的未宣告前綴也拒——規則對每個掃到的 part 一律套用；`settings.xml` 幾乎從不
  帶自己的 rels（1025 份真實文件中 3 份），所以通常不在範圍內。消費 `isConsistent` 當 save gate 的 consumer（che-word-mcp）會對這些封裝拒絕存檔——這是
  刻意的：全部都是「回報管道不該對讀不懂的東西說沒事」。
- **效能：inspector 現在付的是 reader 的解壓成本，比 3.6.4 慢、不是快**（release build、740 份真實 .docx；三代在**同一輪交錯**
  跑三回合、每檔 3 次取平均、各取三回合最小值——不同時段量測的合計可差 ±20%、中位數與單檔可差更多（verify R6 另一時段量到 3.7.0 中位數 +36%），只有同輪並列的數字可以互比）：

  | | 合計 740 份 | 中位數／份 | 最慢單檔 | 24.6 MB 樣本 |
  |---|---|---|---|---|
  | 3.6.4 `17e9f38`（archive 直讀 + regex）| 2156 ms | 0.23 ms | 300 ms | 33 ms |
  | rc2 `92befb9`（archive 直讀 + `lowercased()` 索引）| 1795 ms | 0.14 ms | 234 ms | 36 ms |
  | **3.7.0**（`ZipHelper.unzip` 解壓 + 磁碟讀回）| **7247 ms** | **6.95 ms** | **300 ms** | **105 ms** |


  每份多出的約 7 ms 是固定的解壓 IO（位元組進記憶體預掃、寫出私有副本、解出所有 part、重設權限位、掃完刪除）；rc2 那個 0.84× 是靠索引模擬檔案系統換來的，
  verify R3 證明那個模擬本身就是靜音開關（見 Fixed）。這是 save gate 的成本（每次存檔一次），與存檔本身寫 zip 同量級；
  兩個入口（`of:` 與 `ofPackageAt:`）都把位元組讀進記憶體、預掃、再寫一份 owner-only 的私有副本解壓；`ofPackageAt:` 只是
  省掉呼叫端自己讀檔，不省寫出。#138 的 payload（2 KB、註解未閉合）6026 ms →
  約 2–3 ms（含解壓與私有副本；rc2 時代不解壓是 0.2 ms）。**debug build 下數字全變**（預檢是 Swift），量測務必 `-c release`。
- **磁碟與對抗軸的成本也要一併知道**（verify R4 security）：3.6.4 的 inspector 純記憶體、零磁碟；3.7.0 每次檢查把整份封裝解壓到
  `FileManager.default.temporaryDirectory`（`ooxml-swift-inspector/<UUID>/`——與 reader 的 `che-word-mcp/` 命名空間分開，
  reader 端「有沒有漏暫存目錄」的檢查不受並行 inspection 干擾（verify R5 regression：共用時兩個既有 hermetic 測試在有並行
  inspector 工作時必然失敗）；命名空間目錄與 UUID 目錄建立時即 0700（`mkdir`／`mkdirat` 帶 mode；**既有的命名空間目錄若不是 0700 會被改成 0700**——舊版建立的 `che-word-mcp/` 預設 0755，升級後第一次讀檔就會發生，verify R7 requirements N-R7-4）、私有副本 `openat(O_CREAT|O_EXCL, 0600)` 原子建立（inode 從未以其他 mode 存在）；回傳前刪除，屬 best-effort——失敗路徑先把整棵樹改回 owner-writable 再刪（封裝把目錄 entry 存成 0300／0400／0500 時 `removeItem` 原本刪不掉、整棵樹含私有副本留在共用命名空間，verify R7 logic N-L1-R7／security S-R7-3），仍刪不掉時印到 stderr、不回報給呼叫端；兩條 walk 都用 `lstat`＋`fchmodat(AT_SYMLINK_NOFOLLOW)`，永不跟隨 link（verify R8：`chmod` 曾跟著解壓樹裡被植入的 link 改到樹外檔案的 mode）——嚴格 walk 遇到 link 或特殊檔直接拒；建立目錄就失敗時不清理也不報（沒有東西可清）；所有錯誤訊息不含任何**檔案系統**路徑（封裝內部的 entry 名稱會出現，見下；清理失敗時 stderr 那一行刻意帶路徑——那是唯一有用的地方）、描述由 errno／error code 產生而非錯誤文字（verify R8：對文字做 token 過濾會留下帶引號的路徑、又砍掉只是以 `/` 開頭的字）；封裝自帶的 entry 名稱、rels 訊息裡的每個 relationship id、以及成因訊息裡的姊妹屬性名（**只會是 merge 真正會讀的四個屬性之一**——`Id`／`Type`／`Target`／`TargetMode`；R11 DA N-DA11-3：具名任意屬性等於指認旁觀者，`xmlns:foo='urn:x'` 單獨存在根本不造成拒存，照訊息去修會拿到同一則拒存），進訊息前一律跳脫（含反斜線與反引號本身——R11 security N-S11-1：字面 `\u{202E}` 與真的 U+202E 曾渲染成同一串、無法回推；N-S11-3：id 裡的反引號能關掉訊息用來包住攻擊者文字的 code span）——判準是 Unicode 屬性、不是手寫清單：一般類別 Cc／Cf／Zl／Zp 的 scalar、以及 Default_Ignorable_Code_Point 為真的 scalar（涵蓋控制字元、U+2028／U+2029、零寬字元、雙向控制、BOM、軟連字號 U+00AD、U+061C、U+180E、變體選擇器、U+FFF9 等）——最多顯示 120 個 scalar、渲染結果封頂 480 字。**「可見文字原樣通過」只對不含不可見連接符的文字成立**——emoji 的變體選擇器與 ZWJ 屬 Cf／DI，會被跳脫（`❤️` 顯示成 `❤\u{FE0F}`），這在錯誤訊息裡是刻意的；Zs（NBSP 等）不在判準內，同形空白不區分（R11 logic N-L11-4、regression N-REG11-4）。（verify R8 security N-S8-1：entry 名裡的換行曾偽造出第二行輸出；R9 security N-S9-1／N-S9-2：parser 解出的 id 逐字進訊息可注入真換行、U+2028 對渲染端同樣是換行；R9 logic：轉義展開後「120 字」不成立；R10 requirements N-R10-2／security N-S10-3：fix round 9 的手寫清單漏掉 U+00AD／U+061C／U+180E／U+FFF9；R10 security N-S10-1：姊妹屬性名曾逐字進訊息、9000 字 1:1）；entry 名相對於解壓 root 的計算把 root 只解析一次、item 先比未解析路徑（R10 security N-S10-4：每項各解析一次 root 讓 32 000 個 entry 的走訪慢約 1.6×）；`PackageInspector` 的錯誤描述同樣由 code 產生、讀 part 失敗也包成 `invalidDocx`（R10 DA N-DA10-6：原始 `NSError` 的 `userInfo` 帶暫存路徑，`String(describing:)` 會印出來）；同 uid 競態把整棵樹 rename 走時清理不再印偽警告（verify R8 security N-S8-3：存在性檢查本身 TOCTOU，競態期間曾印 793 行帶路徑偽警告）；
  `of:` 版本不再先寫 scratch 檔，兩個入口都寫一份私有副本），**峰值磁碟 ≈ 解壓後大小 ＋ 一份私有副本，沒有上限**——1 MB 的 zip bomb 解出 1 GB、4 MB 解出 4 GB 就吃那麼多（清理正常，殘留 0），且 `TMPDIR` 不能把它導到有配額
  的卷。對抗性的 xmlns 密集 part（200 元素 × 4000 xmlns、4 MB）inspector 26.7 s（3.6.4 是 1.0 s，reader 63 s）。兩者都歸 #130。
- **inspector 從純函式變成會寫暫存檔的函式**，這是 3.6.x 消費者升級最該知道的一件事。解壓政策與 reader 共用（`ZipHelper.unzip`）：
  會解壓成 symbolic link 的 entry、含 `..` 成分、絕對路徑、空或含 NUL 路徑的 entry 一律先拒、**不解出任何 entry**——verify R4
  security 實測 ZIPFoundation 0.9.20 對「指向 `.` 的 symlink ＋ `..` 成分」的合取擋不住（`isContained` 逐字收合、核心原地解析），
  能在解壓目錄外建立任意路徑的檔案；3.6.4 的 **reader** 本來就有這個洞，3.7.0 一起關掉。**預掃與解壓看的是同一份不可變位元組**
  （verify R5：先掃一次 URL、再開一次 URL 解壓，兩次開啟之間換掉來源檔就把逃逸鏈換回來）：位元組先進記憶體、以 in-memory
  archive 預掃，再寫成 UUID 命名的私有副本解壓；`imageConsistencyReport(of: Data)` 因此不再先寫 scratch 檔。真實語料 0/740
  含這些 entry。
- 已知的不對稱（follow-up）：strict-namespace 的 image relationship inspector 收、reader 的 `RelationshipType.image` 只認 transitional
  → #143。
- **語意面 740 份真實 .docx 逐檔對照 3.6.4**：`isConsistent` / 孤兒 / 宣告 零差異、零 `unparsableParts`、零新增不可存檔
  （9 次 SIGTRAP 變具名拒絕；738 份 rels 中零筆命中上述九種被拒形狀）。三個非語意差異：(1) `mediaEntryCount` 不再把
  `word/media/` 這個**目錄 entry** 算進去（3.6.4 與 rc2 都算；740 份中 7 份因此少 1，那不是 media）；(2)
  `declaredImageRelationshipRefs` 的 part 順序改為 document 先、其餘依路徑排序（同一 part 內仍是宣告順序；rc2 是封裝順序）；
  (3) `ImageRelationshipRef.part` 對 document 一律是 `word/document.xml`（reader 的名字），其餘 part 是 `word/` 加上檔案系統列出的子路徑拼法。
  另有一份沒有 `word/document.xml` 的封裝（主文件在 `word/document2.xml`）從「一致」變拋錯——reader 對它本來就是
  「找不到 word/document.xml」。
- 上限離真實資料很遠：740 份中只有 2 份含 XML 註解、零份註解內含 `--`、最寬的 start tag 37 個屬性（上限 4096）。namespace
  處理對 1025 份真實 .docx（3590 個 part）零附帶影響（verify R3 requirements lens 實測）。
- 大小寫等價的重複 entry、`./` 路徑成分、U+017F 這類名字，在**大小寫敏感**的暫存卷上兩邊的行為會一起改變（都開得起來、
  都各自視為不同檔案；`word/Document.xml` 在那種卷上是另一個 part，會被當成自己的 part 掃）——這是設計：inspector 不再對名字
  有自己的意見。唯一的例外是「哪些 part 算 `.xml` part」：inspector 問檔案系統「`<stem>.xml` 是不是同一個檔」，所以在大小寫敏感卷上
  `word/DOCUMENT.XML` 不算 `.xml` part、不會被掃、也不進 `unparsableParts`（verify R6 security N1；出貨平台上不可達，與 #144「非 `.xml` 名字的 part 不對帳」同一類）。本機實測（macOS 27，系統卷 APFS 大小寫不敏感）`FileManager.default.temporaryDirectory` 落在系統卷、且不受
  `TMPDIR` 影響；這是量到的現況，不是 Foundation 的保證。
- 1500+ 個測試（含既有 #175 家族）全綠、28 個既有 env-gated skip（精確數字見 PR）。fix round 11 依 verify R10 DA 的 mutation probe 補四個守衛測試：私有副本在解壓期間一律 0600、extraction walk 不跟隨走訪中被換入的 link、writer 的 `<Relationship>` 標籤名界線（`<Relationship-2>` 誘餌不成為成因）、`decodeBudget`——四處行為本來就對，但把它們改回舊寫法時 1546 個測試全綠。

## [3.6.4] - 2026-09-03

### Fixed

- **Graft no longer touches the document element** (PsychQuant/macdoc#175 verify R3, logic N1 —
  a 3.6.3 regression). 3.6.3 repaired missing namespace declarations by setting attributes on the
  root, which marked the root dirty and sent the writer down the synthesized-tree branch: a CRLF
  prolog came out as LF and a trailing epilog was dropped on 70 of 80 real files (3.6.2 preserved
  both). Declarations now go on the grafted `<w:p>` itself, only for prefixes the root lacks or
  binds to a different URI (logic N2). The root, its prolog and its epilog are byte-identical after
  a graft; the namespace-repair loop can no longer leave the tree half-modified (regression R3-4).

### Corrected

- The 3.6.3 entry said real Word documents "were unaffected" by the declaration repair. They were
  not: 26 of 27 real files had `xmlns:a` / `xmlns:pic` added to their root (harmless for Word,
  but a byte change — R3 requirements). With 3.6.4 nothing outside the grafted paragraph changes.
- Scope of the graft, stated precisely: it applies to **`appendParagraph`** when the part is not
  already typed-dirty — i.e. the appended image is the first typed change to `document.xml` in the
  session. Anchored inserts (`insertParagraph(at:)`, `insertImage(at: index)` and the other
  `InsertLocation` forms) and any earlier typed mutation still re-serialize the part from the typed
  model, which is lossy for some real files (PsychQuant/ooxml-swift#133). The 3.6.2 entry's
  "append-image no longer triggers that path" holds only under that condition.


## [3.6.3] - 2026-09-03

### Fixed

- **Grafted paragraphs declare their namespace prefixes** (PsychQuant/macdoc#175 verify R3, codex F1).
  3.6.2's graft parsed the paragraph under a scratch wrapper's declarations, but those declarations
  did not travel with the node: on a document whose root declares only `xmlns:w`, the written
  `document.xml` used undeclared `w14:` / `wp:` / `a:` / `pic:` prefixes and was not well-formed
  (Word refuses such a file). Every prefix the grafted subtree uses is now declared on the document
  element when missing (its open tag is re-emitted; children still blob-copy); a prefix with no
  known URI makes the graft fall back to the typed path. Real Word documents already declare these
  prefixes and were unaffected.
- **`PackageInspector` nested-part path formula** (codex F5): OPC places the relationships of
  `<dir>/<name>` at `<dir>/_rels/<name>.rels`, so `word/charts/chart1.xml` is served by
  `word/charts/_rels/chart1.xml.rels` — 3.6.2 looked under `word/_rels/charts/…` and never found it.


## [3.6.2] - 2026-09-03

### Fixed

- **Non-representable appends are grafted into the live tree instead of re-serializing
  `word/document.xml` from the typed model** (PsychQuant/macdoc#175 verify R2). The R2 regression
  lens A/B-tested 27 real documents with che-word-mcp's settings: 3.6.0/3.6.1's typed-dirty
  fallback rewrote body text in 4 of them (one document lost 73 paragraphs) because the typed model
  is lossy for real Word files. `appendParagraph` now serializes only the new paragraph, parses it
  under the document's namespace declarations, detaches it from the scratch buffer, and inserts it
  before `<w:sectPr>` — every other byte of the part is blob-copied. The part becomes tree-fresh;
  if a prior typed mutation left the tree stale, the typed-dirty path is used as before. This also
  closes the append case of #129 (tree-backed documents keep their existing drawings).
- **Run-layer tree-backed guard**: a `Run(xmlNode:)` inside a detached paragraph exposed stub
  properties and slipped through the whitelist (R2 logic N1) — guarded like the paragraph layer.
- Whitelist consults `Paragraph.hasSourcePositionedChildren` in addition to the explicit list, so
  the two cannot drift (R2 regression M4).
- `PackageInspector`: commented-out `<Relationship>` elements are not declarations; a `>` inside a
  quoted attribute value no longer hides the element (fail-open); nested parts
  (`word/charts/…`, `word/diagrams/…`) are included.
- The tree-backed known-limitation test is now `strict` (the fixture reproduces #129).


## [3.6.1] - 2026-09-03

### Fixed

- **`appendParagraph` whitelist completed at the `Paragraph` layer** (PsychQuant/macdoc#175 verify R1).
  3.6.0's `isOpPayloadRepresentable` guarded `Run`/`RunProperties` completely but missed seven
  source-positioned `Paragraph` collections — `commentRangeMarkers`, `permissionRangeMarkers`,
  `proofErrorMarkers`, `smartTags`, `customXmlBlocks`, `bidiOverrides`, `unrecognizedChildren`
  (four of them carry visible run text) — plus `rFonts.cs`; each was proved lost on append by
  probe tests. All are guarded now (typed fallback), and tree-backed paragraphs
  (`Paragraph(xmlNode:)`, whose getters return stubs the whitelist cannot see) never take the
  fast path. `w14:textId` and `xml:space="preserve"` are now **projected** into the op payload
  instead of being dropped — leading/trailing whitespace on an appended paragraph no longer
  disappears in Word.
- **`PackageInspector` scopes relationship ids per part.** 3.6.0 read declarations from
  `document.xml.rels` only and matched references across every `word/**.xml`, so header/footer
  image orphans were structurally invisible and a `rId` referenced by a header could mask the
  same `rId` orphaned in the body. Every `word/_rels/*.rels` is now compared against its own
  part; XML comments are stripped before scanning; both quote styles and any namespace prefix
  are accepted; `Type` is matched by exact `/image` suffix. New `orphanImageRelationshipRefs`
  (part-qualified) is the authoritative signal; `orphanImageRelationshipIds` keeps the
  document-part bare-id view for 3.6.0 callers. Coverage limits are stated in the doc comment.

### Noted

- 3.6.0's fix also covered `insertPageBreak(at: nil)` and `insertSectionBreak(at: nil)`, which
  were silently dropped by the same projection — unreported at the time.
- **Known limitation** (PsychQuant/ooxml-swift#129): documents opened with
  `wireTreeBackedViews: true` lose existing `<w:drawing>` on any typed re-serialization
  (pre-existing; `insertParagraph(at:)` triggers it on 3.5.0 too). #128 re-routed append-image
  onto that path, so on tree-backed documents the failure changed from "new image lost" to
  "existing images lost". che-word-mcp never enables tree-backed views and is unaffected;
  `Issue175R2WhitelistInspectorTests` documents it as an expected failure until #129 lands.

## [3.5.0] - 2026-08-27

### Added

- Raw-channel slot support (`// @slot-raw <name> <paraId>` grammar token,
  PsychQuant/macdoc#171): slot designation and run-level text substitution on
  documents whose `word/document.xml` rides the raw channel. Structure-aware
  paraId location (only `<w:p>`-owned attributes anchor; `<w:tr>` ids and
  text-content occurrences refuse loudly), depth-aware surgery (`w:txbxContent`
  nesting, `w:pPrChange`/`w:rPrChange`), identity-shortcut defaults keeping
  all-default replay byte-equal, import-time guard re-application, and
  post-surgery well-formedness verification. New error case
  `TranscodeError.rawSlotExecutionFailure`.

## [3.4.0] - 2026-08-20

### Fixed

- **`<w:cols w:space>` 被固定改寫成 720**（PsychQuant/che-word-mcp#176 的殘留）。
  `SectionProperties` 模型有欄數、沒有欄間距，而 `toXML()` 把 `w:space="720"`
  寫成字面值 —— 於是任何使用其他間距的 section，只要 typed model 被重新序列化就會
  被換掉，靜默發生在**完全沒碰版面的編輯**上。

  透過 MCP server 在 A4 表單上實測（用原始回報的 mutation 組合：兩次 `update_cell`
  ＋兩次 `replace_text`，然後存檔）：

  ```
  before  <w:cols w:space="425"/>
  after   <w:cols w:num="1" w:space="720"/>
  ```

  reader 其實早就知道：它自己的 doc comment 就把「a non-720 `<w:cols w:space>`」
  列為已知無法表達的屬性。該註解的另一半 `<w:docGrid w:type>` 已經補上，所以註解一併
  更新，而不是留著描述一個只剩一項的缺口。

  reader 現在分別讀 `w:num` 與 `w:space`。舊寫法用單一 `if let` 串在 `w:num` 上，
  在「有間距、沒欄數」的形狀會把間距整個丟掉 —— 而被實測的那份文件正是這個形狀。

  輸出的屬性順序不變、預設仍是 720，所以沒指定過間距的 section 產出逐位元組相同。
  這點在此很要緊：writer 的 canonical form 對 transcoder 是凍結的，形狀一變，所有
  byte-equality fixture 會跟著移動。已用一條測試釘住「預設情況仍輸出舊字串」。

### 仍未修（回報者自陳無視覺影響）

- `w:rsidR` / `w:rsidSect` 等 revision-save id 仍在重新序列化時遺失。#176 原文將其
  歸類為「僅 revision-save id、無視覺影響，但屬 round-trip fidelity 損失」。

## [3.3.0] - 2026-08-20

### Fixed

- **#106 (partial) — `resyncBodyFromDocumentTree` dropped body-level bookmark
  markers from the typed view.** The rebuild re-typed only `<w:p>` and
  `<w:tbl>`; everything else hit `default: continue`. Measured on a body shaped
  `[p, bookmarkStart, bookmarkEnd, p]` — what any bookmark spanning more than
  one paragraph produces, TOC anchors included:

  ```
  after read              ["p", "bookmarkMarker", "bookmarkMarker", "p"]
  after setParagraphText  ["p", "p"]
  ```

  Editing one paragraph's text removed the document's bookmarks from the
  caller's view of the body. **The bytes were never at risk** — they stay in
  `xmlTrees` and a save still emits them — which is precisely why this lasted:
  every byte-fidelity test passes while it happens. The casualty is the typed
  projection, and that is the thing downstream indexes against (che-word-mcp
  reports insert positions as offsets into `body.children`, its #213), so two
  dropped entries put every later position out by two.

  Same shape as #104 at the call sites #104 did not touch: #104 stopped
  `appendParagraph` from depending on the lossy rebuild, but the eight other
  callers still call it and `setParagraphText` is one of them.

### 已知殘留（未修，刻意）

- Body children with no typed `BodyChild` case — `<w:sdt>`, vendor extensions,
  other `EG_BlockLevelElts` — **still leave the typed view**. Re-typing them as
  `.rawBlockElement` requires serializing a single `XmlNode` back to XML, which
  this layer cannot do: `XmlTreeWriter.emitElement` is private and takes
  `sourceBytes`/`dirtyMap`, and `DocxReader` only manages it because it holds a
  Foundation `XMLElement`. Pinned by an `XCTExpectFailure` test so closing that
  half cannot happen unnoticed. #106 stays open.

### 已知紅燈（既有，非本次造成）

- `MdocxFixtureCorpusTests.testAllFixtures` fails on fixture
  `15-reverse-cli-roundtrip` (canonicalized reverse source ≠ expected source).
  Confirmed pre-existing by stashing this change and re-running — it fails
  identically without it. Full suite otherwise 1417 tests / 0 failures.

## [3.2.0] - 2026-08-19

### Fixed

- **`<w:tcBorders>` 的 `insideH` / `insideV` 在 mutation 後消失**（#99 殘留）。`CellBorders`
  model **根本沒有這兩個欄位**，所以 reader 讀不進、writer 也寫不出——與 #101 當初的
  `<w:tcMar>` 是同一種「model/reader/writer 三側皆無」。實測（released MCP face，帶六個
  子元素的儲存格經 `update_cell` + save）：

  ```
  before: ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  after:  ['top', 'bottom', 'left', 'right']
  ```

- **`<w:tcBorders>` 子元素輸出順序不符 schema**。`CT_TcBorders` 是 `xsd:sequence`
  （top, start|left, bottom, end|right, insideH, insideV, tl2br, tr2bl），writer 原本輸出
  `top, bottom, left, right`。四個邊都在、看起來沒有遺失，但輸出是 schema-invalid；Word
  容忍它，這正是它能一直留著的原因。

### Added

- `CellBorders.insideH` / `CellBorders.insideV`（附帶預設值的 init 參數，既有呼叫端不受影響）。

### Notes

- #99 原本描述的「reader 只讀對角線、四個邊從不解析」**在本版之前就已修好**；本版處理的是
  該 issue 剩下的兩個殘留。issue 描述與現況的落差，是因為當初的證據是用「數元素個數」蒐集的。
- **驗證方法的教訓**：這一輪先後用「元素個數」與「regex 抓自閉合標籤」兩種方式檢查，各自給出
  一個**有信心但相反**的錯誤答案（前者說全部沒事、後者說六個邊框全滅）。writer 從自閉合改成
  顯式結束標籤就足以讓 regex 全盤誤判。只有真正的 XML parse 給出正確結果。要複驗這一族，
  請解析 XML，不要數元素、不要用 regex。
- 同族的 #101（`tcMar`）與 PsychQuant/macdoc#142（`tblPr` 子元素）經同一輪驗證確認**已修好**。

## [3.1.0] - 2026-08-19

### Fixed

- **輸出路徑是既有目錄時，該目錄會被換成檔案並回報成功**（#109）。含 `data.txt` 與
  `nested/deep.txt` 的目錄在 `--force` 下變成一般檔案，exit 0、印「已寫入」，原內容
  無法取回（讀取時得到 `NSPOSIXErrorDomain Code=20 "Not a directory"`）。

  **根因是把「存在」讀成「型別」**：`fileExists(atPath:)` 丟棄型別資訊，於是閘門把目錄
  當成既有檔案、而 `replaceItemAt`（規格上用於檔案）接受目錄目的地並成功。同一個根因
  也解釋了為什麼拒絕訊息說「輸出**檔案**已存在」——使用者被告知一件假事，而訊息本身
  建議的補救（加 `--force`）正是摧毀那棵目錄樹的動作。

  **不是本次 staging 重構引入的**：以 A/B 確認而非讀 code 推斷——完全早於覆寫閘與
  staging 的 **0.6.0** release 行為相同。`replaceItemAt` 自 `96abe91` 起就在
  `writeAuthoringPackage` 結尾，v2.1.0 已在。長期潛伏，因 #108 診斷觸發檔案系統邊界
  情境而浮出。

  修法：閘門改用型別感知的 `fileExists(atPath:isDirectory:)`（同套件 `ZipHelper` 早已
  採用的慣用法），目錄**無論 `overwrite` 與否一律拒絕**——該旗標的語意是「取代既有的
  檔案」，沒有任何讀法授權刪除目錄樹。`publish()` 內另做一次同樣檢查，關掉閘門與寫入
  之間的窗口（同一根因的兩個位置）。

### Added

- **`ScriptPipelineError.outputIsDirectory`** —— 訊息明說是目錄，且刻意不提供覆寫建議。

### Notes

- 新增 public enum case 對 exhaustive `switch` 是 source-breaking；兩個 consumer 目前都以
  `catch let error as ScriptPipelineError` 收尾、非窮舉，但這點在 pin bump 時要重新確認、
  不可假設。
- 殘留：`fileExists(atPath:)` 在本套件他處仍有使用，每一處都可能是「用存在代替型別」的
  同型問題。本版未做該掃描。

## [3.0.1] - 2026-08-19

### Fixed

- **覆寫閘在寫入當下被重新打開。** `publish()` 原本依「輸出路徑目前是否存在」分支，
  而不是依呼叫端給的 `overwrite`。後果：閘門在函式開頭因為路徑上沒東西而放行，若在
  parse / replay / staging 這段窗口內有另一個行為者在該路徑建檔，`publish()` 會在寫入
  當下重新求值、走進 `replaceItemAt` 分支——而該 API 對一般檔案**無條件成功**——於是
  那個檔案被靜默覆寫，儘管呼叫端明確要求不要覆寫任何東西。

  實測（獨立探針，非推論）：`replaceItemAt` 對一個並發建立的檔案回報成功，內容被取代。

  改為依 `overwrite` 分支：拒絕覆寫的呼叫端一律走 `moveItem`，它在目的地已存在時會失敗，
  所以並發出現的檔案得以保存。四種情境皆實測：競態情境拒絕且資料保留（EEXIST），另外
  三條正常路徑照常發布。

  **誠實邊界**：這個競態無法用單元測試決定性重現（需要在窗口中途注入檔案），因此沒有
  常駐測試覆蓋它。保證來自程式碼結構與上述探針，不來自 CI。

  來源：che-word-mcp #180/#181 的 5-lens 驗證輪，由 security lens 提出；logic lens 曾
  判定失敗形式是拋錯而非靜默覆寫，經實測證明該判定有誤。

## [3.0.0] - 2026-08-19

### Breaking

- **`ScriptExecuteResult.written` 由 `String` 改為 `String?`。** `nil` 代表**什麼都沒有
  publish**。這與 `verified` 早已遵守的規則一致——缺席代表「這件事沒發生」，不是
  「發生了而答案是否」。舊形狀無條件回報請求的輸出路徑，即使該路徑上仍是原本的
  位元組；那是一句**正面的假陳述**，比缺少訊號更糟。

- **驗證失敗不再 publish 任何東西。** 舊實作先把重建結果寫到最終輸出路徑，再讀回來
  比對，所以「驗證失敗」這個結論**永遠在原檔已被摧毀之後才抵達**。實測（新測試
  `testFailedVerificationLeavesExistingOutputUnmodified`）：輸出路徑上原本 1299 bytes
  的文件，在一次失敗的驗證後變成 1271 bytes 的重建結果。

  現在改為 staging → verify → move：重建結果寫進**輸出檔同目錄**的暫存路徑，驗過才
  搬進位。同目錄是為了讓最後那步是 rename 而非跨檔案系統的複製。失敗時輸出路徑保持
  原狀——原本有檔就原封不動，原本沒檔就不會憑空出現。

### Added

- **`scriptPipelineExecute(…, overwrite:)`**，預設**拒絕**覆寫既有輸出檔，並在**替換
  腳本之前**就拒絕（不付 parse 與 replay 的成本）。

  這道閘刻意放在共用入口而非任一 wrapper。CLI 早有 `--force`、MCP 完全沒有保護，正是
  因為它長在 wrapper 上——「兩個 face 共用實作所以行為一致」這句保證**只涵蓋共用函式
  內部**，bolt 在單一 wrapper 上的東西依定義就在保證之外。放進入口後，未來第三個
  consumer 不必做任何事就繼承這道保護。

  連帶結果：把同一路徑同時當 output 與 reference（「這份腳本能不能逐位元組重建這份
  文件？」）**必然**指向既有檔案，因此需要顯式 `overwrite: true`。這是正確結果而非
  要繞過的特例——那個 caller 確實在覆寫參考檔。

上游 issue：PsychQuant/che-word-mcp#180（驗證失敗不回錯誤）、
PsychQuant/che-word-mcp#181（覆寫保護只長在 CLI 一側且破壞性寫入早於驗證）。
規格：macdoc Spectra change `script-pipeline-failure-contract`。

## [2.1.0] - 2026-08-19

> 補記：此版當時已打 tag 並推上 remote，但漏了 CHANGELOG 條目。此處補上，避免文件
> 看起來從 2.0.1 直接跳到 3.0.0。

### Added

- **`scriptPipelineExecute`** —— 把 `.mdocx.swift` 腳本執行的編排（parse → replay →
  寫檔 → part 比對）從 che-word-mcp 提升到 `Transcode`，成為單一共用入口，讓
  `macdoc word render` CLI 與 che-word-mcp 的 `execute_script` 由結構保證一致，而非
  靠慣例。`verified` 為 optional：未驗證時缺席，不得被讀成通過。

  規格：macdoc Spectra change `script-pipeline-surface`。

## [2.0.1] - 2026-08-18

### Fixed

- **#104 — `appendParagraph` 覆蓋鄰近的非段落 body child**（#96 引入的迴歸）。
  #96 給 `appendParagraph` 加了一條 op-log 分支，只要文件從磁碟載入就會走它，
  結尾呼叫 `resyncBodyFromDocumentTree()` 後 `return`——繞過原本的
  `body.children.append(...)`。而該 resync 只重建 `p` 與 `tbl`（其註解自承
  「disappear from body.children typed view」），兩者相乘讓 append 變成覆蓋：

  ```
  round-trip 後      [paragraph, bookmarkMarker, paragraph]  count 3
  appendParagraph 後 [paragraph, paragraph,      paragraph]  count 3
  ```

  XML 位元組始終完好（留在 `xmlTrees`），丟的只有 typed 投影——而那正是下游索引的
  依據，所以任何只驗 byte-equality 的測試都看不到它。修法讓 append 精準更新 typed
  view（它知道自己改了什麼），不再走整份重建的有損路徑。

  下游驗收：che-word-mcp 全套從 **7 failures 回到 0**（v2.0.0 下 `Issue61V315PointReleaseTests`
  16 tests 有 7 個 assertion 失敗）。上游 1398 tests / 0 failures。

### 已知殘留（新增）

- `resyncBodyFromDocumentTree` 在**另外 8 個呼叫點**仍會讓非段落子節點從 typed view
  消失（#106）。那是 #96 之前就存在的既有行為，非本次迴歸；要修需先開放節點層的
  XML 序列化能力（`XmlTreeWriter.emitElement` 目前 private 且需 `sourceBytes`/`dirtyMap`）。

## [2.0.0] - 2026-08-18

Word round-trip fidelity — 一次 mutation 不再靜默改寫文件。四個獨立的 reader/writer
缺口合併修復（#84 / #97 / #99 / #101），加上 #96 的 lossless round-trip pipeline。

**Major bump 的原因**：#96 移除了 9 個 public 宣告（含 `Hyperlink.rawChildren` 與數個
`public init`）。已確認 macdoc 與 che-word-mcp 對這些符號零使用，但依 semver 仍屬破壞性變更。

### Fixed — 「一次編輯就換掉整份文件設定」的四個缺口

修復前，任何讓文件 dirty 的操作（哪怕只取代一個字串）都會在重新序列化時丟掉下列內容，
**包含從未被觸碰的部分**。零編輯的 `open` → `save` 走 raw byte channel、不經模型，所以無損
——這正是四者都長期隱形的原因：**只有真的編輯過才會壞，而且沒有任何工具會報錯。**

以一份真實的 A4 官方表單（20 列 × 2 欄）走一次 `updateCell` 實測：

| 元素 | 修復前 | 修復後 | Issue |
|---|---|---|---|
| `<w:tcBorders>` | 40 → **0** | 40 | #99 |
| `<w:tcMar>` | 40 → **0** | 40 | #101 |
| `<w:tblCellMar>` / `<w:tblLook>` | 1 → **0** | 1 | #97 |
| `<w:tblLayout>` | 1 → **2**（重複輸出，無效 OOXML） | 1 | #97 |
| `<w:pgSz>` | A4 `11906x16838` → **US Letter `12240x15840`** | A4 | #84 |
| `<w:pgMar>` | 1276/1077 → 1440 全邊 | 1276/1077 | #84 |
| `<w:footerReference>` | `rId7` → **消失** | `rId7` | #84 |
| `<w:docGrid>` | `type="lines" linePitch="571"` → `linePitch="360"` | 原樣 | #84 |

- **#99 — `DocxReader` 只讀 `<w:tcBorders>` 的兩條對角線**。`CellBorders` 早已宣告四個
  邊框、`toXML()` 早已輸出六個方向，缺口純在 reader（#49 當初只為對角線加）。
- **#101 — `<w:tcMar>` 在 model／reader／writer 三側皆無**。型別複用表格層已在用的
  `TableCellMargins`。順帶修正 `CT_TcPr` 的輸出順序（`vAlign` 原本排在 `tcBorders`／`shd`
  之前，不符 schema sequence；`tcMar` 的正確位置在其間，故排序修正是插入的前提）。
- **#97 — `<w:tblPr>` 的子元素**。採「保留 source XML、只替換真正改動的子元素」策略
  （`sourceOrder(forWMLName:)`），涵蓋 conditional style 與 `mc:AlternateContent` carrier。
- **#84 — `DocxReader` 從不指派 `sectionProperties`**，`DocxWriter` 因此每次都輸出預設
  建構值。效果不是掉一個屬性，是**整段 section 被換成另一份文件的**。紙張尺寸在螢幕上
  看不出來、要列印或轉 PDF 才發現；頁尾常承載版本日期。新增
  `parseSectionProperties`，涵蓋範圍**刻意等於 `SectionProperties.toXML()` 能輸出的集合**，
  使讀寫對稱。

### Added

- `TableCellProperties.margins`（`<w:tcMar>`，#101）
- `DocumentGrid.type`（`<w:docGrid w:type>`，#84）——先前完全未建模。`w:type` 缺席在 Word
  中意謂「無格線」，所以丟掉來源的 `w:type="lines"` 等於把 CJK 行格線關掉、改變中文排版。
- #96：`xmlTrees` 納入 relationship parts；lossless round-trip acceptance corpus。

### Changed (breaking)

- 移除 `Hyperlink.rawChildren`（v1.0 bridge 退場，#96）與 8 個其他 public 宣告。

### 一條值得留下的方法論

四個缺口是**同一個形狀**：writer 寫得出、reader 讀不進 → 重新序列化時補預設值。
這個不對稱**可機械偵測**：

> 對 `w:tcPr`／`w:tblPr`／`w:sectPr` 的每一個 writer 會輸出的子元素，
> reader 必須有對應的 `elements(forName:)` 解析。

寫成測試（枚舉 writer 的 `parts.append` 分支 vs reader 的解析呼叫）比維護元素名清單耐久
——清單會過期，不對稱不會。#219／#221 仍是同一個不對稱的未修實例。

### 已知殘留

- `<w:cols w:space>` 非 720 時不保真（writer 硬寫 720）
- 多 section 文件的 `sectPr` 塌陷仍未修（#219）——本次只驗證單 section
- `<w:tcPr>` 內段落級定址仍缺（PsychQuant/macdoc#156），多段落 cell 的整格覆寫仍會塌段落

## [1.5.0] - 2026-07-18

authoring-canonical-conformance — the authoring path (DocxWriter + typed
models) emits transcoder-canonical document.xml; pure-paragraph self-authored
documents now upgrade to the DSL channel and round-trip byte-equal. Verified
by a two-round 6-AI cross-review (R2 PASS, tag `idd-85-verified`). See
PsychQuant/ooxml-swift#85 (PR #91); follow-ups #87-#90.

### Changed (byte-level behavior — downstream goldens will differ)

- **Create-from-scratch root namespace cloud** — documents built without a
  source archive now emit the full Word-canonical root namespace cloud
  (every `xmlns:*` declaration plus `mc:Ignorable`, values and order captured
  from the real-Word `90_template_ja.docx` baseline) instead of the minimal
  `xmlns:w` + `xmlns:r` pair. Refs PsychQuant/ooxml-swift#85.
- **`w14:paraId` stamping at authoring chokepoints** — paragraphs entering
  through `appendParagraph` / `insertParagraph(_:at: Int)` /
  `insertParagraph(_:at: InsertLocation)` (body-level targets only; table-cell
  targets stay attribute-free) receive a generated 8-uppercase-hex paraId
  unique within the document. Caller-preset IDs pass through verbatim; parsed
  paragraphs are never backfilled. Legacy captured roots lacking `xmlns:w14`
  gain the declaration when (and only when) stamped content requires it.
- **Authoring `document.xml` is transcoder-canonical** — no inter-element
  whitespace; `<w:cols>` attribute order matches the reducer's canonical emit
  (`w:num` before `w:space`). Pure-paragraph authoring documents now
  reverse-extract on the DSL channel (per-part coverage 100%) and round-trip
  byte-equal (export → execute).

Consumers pinned `from: "1.4.0"` (che-word-mcp — PsychQuant/che-word-mcp#173;
macdoc) pick these byte-level changes up on their next `swift package update`
after the release tag and refresh authoring goldens accordingly.

## [1.4.0] - 2026-07-09

word-canonical-forms — real Word documents upgrade from the raw byte-equal
floor to the typed DSL channel, and content slots work on them. Additive
throughout (no breaking change). See PsychQuant/macdoc#131.

### Added
- **Form-gap measurement** (Phase 1): `ReverseExtractor.Result` gains
  `formGaps: [FormGap]` (`partPath` / `xmlPath` / `contentClass`), empty on a
  clean upgrade. The bail path records the XML path of the first unsupported
  form, turning the extractor into a self-reporting work queue.
- **`setDocumentRoot`** op + `RootAttribute {prefix, localName, value}`:
  order-significant wholesale replacement of `<w:document>` root attributes
  (the foreign-namespace cloud + `mc:Ignorable`). Extraction emits it first
  when the reference root differs from the authoring default.
- **`setParagraphContent`** op + `InlineItem` (`.run` | `.marker`) +
  `InlineMarker {localName, attributes}`: paragraph inline content becomes an
  ordered run|marker sequence, carrying `bookmarkStart`/`bookmarkEnd`/
  `proofErr`/comment markers verbatim as opaque inline nodes in position.
- **`setDocumentProlog`** op: carries Word's CRLF XML declaration
  (`<?xml …?>\r\n`) so the prolog survives byte-equal.
- **Word-canonical payload vocabulary** (additive `ParagraphPayload` /
  `RunPayload` / `SectionPayload` fields): rsid family (`rsidR`/`rsidRPr`/
  `rsidRDefault`/`rsidP`/`rsidSect`), `textId`, `xml:space="preserve"`
  (`preserveSpace`), rFonts long-tail (`hAnsi`/`hint`/`asciiTheme`/
  `eastAsiaTheme`/`hAnsiTheme`), `bCs`/`iCs`/`szCs`, first-line/hanging char
  indents, paragraph-mark run properties, `docGrid`, section `type`, and the
  numeric `pgSz` code — each stamped in the measured Word attribute order
  behind the existing trial-rebuild byte-equal gate.
- **Op-level content slots** (task 3.2b): the slot mechanism now covers
  *formatted* paragraphs that ride the raw `// @op` escape (not just
  DSL-spellable `Paragraph(id){text}`). `ScriptExporter.exportSwift(log:slots:)`
  classifies each slot as DSL or op-level; op-level slots emit a
  `// @slot <name> <paraId>` directive and `ScriptImporter.parse` substitutes
  the paragraph's text-bearing op (single-run `setRuns` preferred, else
  non-empty `appendParagraph` text) with the call-site value. Strict mode: a
  paragraph with no unambiguous text target throws `slotDesignationFailure`.

### Changed
- Operation taxonomy 35 → 38 (`setDocumentRoot`, `setParagraphContent`,
  `setDocumentProlog`). `XmlTree` gains `synthesizedProlog` for the CRLF
  declaration branch.

### Notes
- `90_template_ja.docx` (real JPA template) document.xml now upgrades to the
  DSL channel with per-part coverage 100% and `--slot` works end-to-end on it.
  document-fixture stays on the raw channel (out-of-scope structures) — no
  regression. Payload struct layouts changed: run `swift package clean` in
  downstream consumers after bumping.

## [1.3.0] - 2026-07-08

format-alignment-engine Phase D — named content slots + gated visual-diff
harness + end-to-end acceptance. See PsychQuant/macdoc#130.

### Added
- **Content slots** (task 4.1, `template-content-slots`):
  `ScriptExporter.exportSwift(log:slots:)` emits a parameterized script —
  designated paragraphs' text becomes Swift function parameters
  (`func makeDocument(title: String, …)`), the call site carries the
  extracted content as default arguments, and every non-slot op is emitted
  exactly as the canonical form. `ScriptImporter.parse` understands the
  parameterized form (signature, bare-identifier slot references,
  call-site bindings). Strict mode: unusable designations throw the new
  `TranscodeError.slotDesignationFailure` — no inference, no silent
  degradation. Empty slots delegate to the canonical exporter
  (no-designation invariant, task 4.2: byte-equal Stage B, pinned).
- **Visual-diff harness** (task 4.3, `docx-visual-diff-testing`):
  `VisualDiffTests` gated behind `RUN_WORD_INTEGRATION=1` — docx→PDF via
  live Microsoft Word (AppleScript), PDFKit/CoreGraphics page render,
  per-page pixel-difference ratio vs threshold. Identical-documents-pass +
  layout-drift-caught scenarios; loud skip without the gate or Word.
- **Acceptance run** (task 4.4): `FormatAlignmentAcceptanceTests` — synthetic
  five-layer (57.5% DSL coverage), committed CJK template (honest 0%), and
  env-gated real template (`MACDOC_TEMPLATE_DIR`) through reverse → script →
  rebuild → Stage B, printing the coverage numbers recorded in macdoc's
  docs/format-alignment-baselines.md.

## [1.2.0] - 2026-07-08

format-alignment-engine Phase B — five-layer reverse extraction with the
byte-equal upgrade rule (raw→DSL upgrades accepted only when the trial
rebuild reproduces the source bytes; Decision 3, no canonical-form
exemptions). See PsychQuant/macdoc#130.

### Added
- **Payload additive extensions** (task 2.1): `RunPayload` gains
  fontAscii/fontEastAsia/sizeHalfPoints/underline/vertAlign;
  `ParagraphPayload` gains alignment/spacing*/indent*/numId/numLevel;
  new `SectionPayload` + `HeaderFooterReference`. All optional — v1.0.x/v1.1
  JSONL sidecars decode unchanged.
- **`Operation.setSectionProperties(at:section:)`**: typed `<w:sectPr>`
  stamping — `at: nil` = trailing body sectPr, `at: <paragraph>` = mid-body
  section break inside that paragraph's pPr (placed last per CT_PPr).
- **`Operation.appendTable(in:table:)`** (task 2.5): one-op table authoring
  from `TablePayload.cells` (additive row-major grid text) — no table
  ElementID needed, so it round-trips scripts losslessly. Canonical minimal
  form: `tblGrid` of bare gridCols + rows of single-paragraph cells.
  Operation taxonomy 33 → 35 cases.
- **ReverseExtractor** (`Transcode/ReverseExtractor.swift`, tasks 2.2–2.5):
  full-package reverse with the upgrade rule — document.xml is trial-rebuilt
  from typed ops (paragraph pPr, run rPr, sections, canonical tables) and
  upgraded to the DSL channel only on byte equality; everything else (and
  every failed trial) stays on the raw channel. `Result.rawReasons` names
  the content class that blocked each upgrade ("table", "hyperlink",
  "byte-mismatch", …) for the coverage report.
- **Reducer stamping**: makeParagraph builds full pPr (pStyle, numPr,
  spacing, ind, jc in CT_PPr order); setRuns builds full rPr (rFonts, b, i,
  color, sz, u, vertAlign in CT_RPr order).
- **UpgradeClassGuardTests** (task 3.3): parameterized regression pin — every
  upgraded content class must keep Stage B green through the full script
  round-trip.

### Fixed
- **ScriptExporter lossy paragraph block**: the DSL `Paragraph(…) { text }`
  spelling silently dropped the new pPr fields; payloads carrying any
  extended field now fall back to the lossless `// @op` escape.

## [1.1.0] - 2026-07-08

format-alignment-engine Phase A — dual-track acceptance foundation (raw-channel
byte-equal floor + DSL coverage metrics). See PsychQuant/macdoc#130. (The v1.1.0
tag points at the code commit; this CHANGELOG entry lands in the follow-up docs
commit on main.)

### Added
- **PartFidelity** (`Transcode/PartFidelity.swift`): per-part byte-diff (Stage A
  per-part verdict, Stage B full-set verdict, first-divergence offset) and
  DSL/raw coverage accounting — the truthful imitation metric for the
  format-alignment pipeline.
- **`Operation.carryPart(partPath:xml:)`** + all-parts raw channel: sibling XML
  parts (styles.xml, settings.xml, rels, `[Content_Types].xml`, …) ride the
  rebuild script verbatim through the `// @op` escape, stored on
  `WordDocument.carriedParts`, and emitted byte-exact by
  `writeAuthoringPackage` (raw takes priority over synthesized parts) — the
  byte-equal floor of the dual-track contract. Operation taxonomy 32 → 33 cases.
- **RawPartChannel** (`Transcode/RawPartChannel.swift`): `readAllParts`
  (container-normalized package reader — Stage C zip layout is out of contract),
  `carriedPartOps` (reverse: package → carryPart ops), and `partLevelCoverage`.

### Notes
- Additive, no breaking change; existing JSONL sidecars decode unchanged.
- `carryPart` carries XML text parts only; binary media (images/fonts) stay
  outside the raw channel pending a base64 channel, and the coverage metric
  reflects that gap honestly.

## [1.0.3] - 2026-07-06

7.x release-verify panel, third fix batch.

### Fixed
- **ElementID cross-space collision guard** (7.2 panel P1): `w:id`/`r:id`
  values are independently numbered per OOXML feature (bookmarks, footnote
  references, revisions, …) yet derive identical ElementID raw strings. The
  reducer's node lookup now collects matches for collision-prone ID forms and
  refuses loudly (elementNotFound) on ambiguity instead of silently mutating
  the first match. `w14:paraId`/`lib:` UUID forms keep the fast path.

### Added
- End-to-end pin for the mixed-generation mutation scenario (7.6 panel P0):
  op-based `apply` followed by a legacy typed edit on the same part — the
  legacy edit survives the save (fixed by v1.0.2's `markTypedDirty`; this
  release adds the missing end-to-end regression test).

## [1.0.2] - 2026-07-06

7.x release-verify panel, second fix batch (sync/write fidelity).

### Fixed
- **[P0] Word-import paraId fidelity**: Word-added paragraphs keep their real
  `w14:paraId` end-to-end (import payload + reducer stamp) — a flush no
  longer erases Word's identity from disk.
- **[P1] Stale-shadow guard**: all typed-mutation call sites route through
  `markTypedDirty`, which clears tree freshness — a reducer-era tree can no
  longer silently overwrite (or wholesale drop) a later direct typed change
  at write time. This supersedes the v1.0.0 migration note's risk
  description: mixing op-based and legacy edits on one part is now safe.
- **[P1] Generic-part flush**: op-refreshed parts with no typed-writer branch
  (customXml/theme/webSettings/…) now reach the package.
- **[P1] Import snapshot persistence**: `importFromDisk` persists a fresh
  snapshot — reopening before `flush()` no longer replays the same Word diff.
- **[P1] `WordDSLSwift.save` backup capture**: a pre-existing target that is
  unreadable at backup time aborts the save before any write (previously
  rollback could delete the user's file).
- **[P2]** `DocxChangeDetector.poll` baseline ordering; `setText` keeps
  bookmark/commentRange/proofErr siblings; `saveWithSidecars` gains
  backup/rollback across its three writes. **[P3]** `setRuns` validates its
  target is a `<w:p>`.

## [1.0.1] - 2026-07-06

7.x release-verify panel, first fix batch (tree parser robustness).

### Fixed
- Recursion depth guard (limit 1024) — hostile nesting now throws catchable
  `nestingTooDeep` instead of an uncatchable stack-overflow SIGSEGV.
- UTF-8 BOM before the XML prolog is skipped (BOM-emitting tools' parts
  parsed as total failures before).
- Literal `\n`/`\r`/`\t` in attribute values re-escape as character
  references — conformant readers no longer normalize them to spaces on the
  dirty re-serialize path.
- Test-suite privacy: personal-path fixture reference replaced with an
  env-gated skip.


## [1.0.0] - 2026-07-06

`word-aligned-state-sync` Phase 5 — the migration that began at v0.30.0
completes: **one IO path, tree-based.**

### The v0.30 → v1.0 arc

| Release | What landed |
|---------|-------------|
| v0.30.0 | `XmlNode` lossless tree foundation (byte-faithful parse/serialize) |
| v0.31.x | Typed views become tree-backed (opt-in `wireTreeBackedViews`, `ElementID`) |
| v0.32.0 | Event-sourced operation log + JSONL/snapshot sidecars (opt-in) |
| v0.33.x | `SyncOrchestrator` bidirectional Word/Swift alignment + OOXML-mirror op taxonomy (#128) |
| v0.34.x | `.mdocx` script transcoder + WordDSLSwift result-builder runtime |
| **v1.0.0** | Tree becomes the only IO path; `rawChildren` bridge removed |

### Changed — BREAKING

- **Reads are tree projections.** Every XML part's typed parse now consumes
  `XmlTreeWriter.serialize(tree)` instead of raw disk bytes. The tree is the
  single path that reads XML from disk; `typed = f(tree)` holds structurally.
- **Writes are tree emissions.** Every part that reaches the package comes
  out of `XmlTreeWriter.serialize`: reducer-refreshed parts (`treeFreshParts`)
  serialize the live tree directly; parts emitted by typed writers are
  materialized back through the tree (`finalizePartFromTree`) before packaging.
- **`RunProperties.rawChildren` removed.** Unknown `<w:rPr>` children
  (w14:* effects, vendor extensions) are preserved by the tree path, not a
  string-XML escape hatch on the typed model.

### Migration note — direct typed mutation is deprecated

Mutating the typed model directly (`document.body.children = [...]`,
`replaceText`, `acceptRevision`, …) still works, **but its fidelity contract
changed**: a directly-mutated dirty part re-emits through the typed writer,
and unknown `<w:rPr>` content the typed model cannot represent no longer
survives that path (the rawChildren bridge that used to patch this is gone).
**Full-fidelity editing goes through the operation log** — `apply(operations:)`,
the typed setters, `WordEdit`, or the WordDSLSwift authoring surface — where
the reducer mutates the tree itself and nothing is lost. The direct-mutation
API surface migrates to op-based implementations incrementally; each migrated
API regains the full-fidelity guarantee automatically.

- Routing fix surfaced by the migration: `appendParagraph(in: nil)` on a
  multi-part document routes directly to `word/document.xml`.
- Downgrade guidance: see `docs/downgrade-matrix-word-aligned-state-sync.md`.
- Benchmarks (memory/perf risk bars): `docs/benchmarks-word-aligned-state-sync.md`.

Verified: ooxml-swift 1171 tests; che-word-mcp 297 tests against this head;
macdoc CLI full suite; live Microsoft Word round-trip (gated).


## [0.31.4] - 2026-05-07

### Added — OperationReducer (Phase 2b — tasks 3.9-3.14)

Phase 2b of `word-aligned-state-sync`: pure-replay reducer that consumes the
v0.31.3 OpLog data structures and materializes `XmlTree` state by replaying
log entries in source-array order. Spectra change `operation-reducer-impl`.
Ships as v0.31.4 (additive minor patch); v0.32.0 GA tag waits for Phase 2c
(`operation-log-setter-wiring-impl`) which wires typed-view setters to emit
ops + adds sidecar persistence.

**Zero public-API risk** — every new type lives in `Sources/OOXMLSwift/OpLog/`;
the only modifications to existing v0.30.0 files are `internal`-visibility
additions (`XmlNode.deepClone()` / `XmlTree.deepCopy()`).

#### What landed

- `OperationReducer` enum-namespace (`OpLog/OperationReducer.swift`) — five
  `public static func` entry points:
  - `materialize(log:base:) throws -> XmlTree` — pure function; replays every
    `log.entries` on a deep-clone of `base`. Caller's tree is never mutated.
  - `state(log:base:at:) throws -> XmlTree` — time-travel snapshot via the new
    `ReplayPoint` enum (`.latest` / `.index(Int)` / `.timestamp(Date)`).
  - `undo(_:log:base:) throws -> XmlTree` — replays the log with the targeted
    op replaced by its inverse (Phase 2b inverse coverage: `setText` and
    `setParagraphStyle` only; other ops throw `.cannotUndo`).
  - `redo(_:log:base:) throws -> XmlTree` — replays the log, skipping the
    `.undo` entry that references the target opID.
  - `blame(elementID:log:) -> LogEntry?` — backwards walk; returns the most
    recent entry whose op references the given ElementID.
- `ReplayPoint` enum — `Equatable, Sendable` time-travel point. Cases:
  `.latest` (replay all), `.index(Int)` (replay first N), `.timestamp(Date)`
  (replay every entry with `timestamp <= cutoff`, in source-array order).
  `.index(0)` returns base unchanged; `.index(log.entries.count)` is
  equivalent to `.latest`; out-of-range index throws `.malformedOp`.
- `ReducerError` typed error enum — four cases:
  `.elementNotFound(opID:elementID:)`, `.malformedOp(opID:reason:)`,
  `.cannotRedo(targetOpID:)`, `.cannotUndo(targetOpID:)`. The reducer never
  swallows errors — every failure surfaces to the caller.
- `OperationReducerCache` actor (`OpLog/OperationReducerCache.swift`) —
  `public actor` exposing `materialize(log:base:) async throws -> XmlTree`.
  Stores the last `(logLength, materializedTree)` pair keyed by
  `ObjectIdentifier(base.root)`. On hit (`cached.logLength <= log.entries.count`),
  replays only the tail (`log.entries[cached.logLength..<log.entries.count]`)
  on a deep-clone of the cached tree. Implicit invalidation only — no public
  `invalidate()` API. Process-local; disk-backed sidecar caching is a
  Phase 2c concern.

#### Changed — internal additions to v0.30.0 types

- `XmlNode.deepClone() -> XmlNode` (internal extension in `Tree/XmlNode.swift`)
  — recursive clone; copies attributes, libraryUUID, namespaceURI; sets
  `sourceRange = nil` and `isDirty = true` on every cloned node (synthesized
  nodes are dirty by definition per the v0.30.0 contract).
- `XmlTree.deepCopy() -> XmlTree` (internal method on `Tree/XmlTree.swift`)
  — pairs the deep-cloned root with the same `sourceBytes` (Data is value-
  typed; safe to share).

Both methods are `internal`-visibility additions; the public v0.30.0 API
surface is unchanged.

#### Apply scope (Phase 2b — narrow on purpose)

The reducer's `apply` dispatch implements only `setText`, `setParagraphStyle`,
`batchBegin/End` (no-op markers), `undo` (interpreted), and `unknown` (opaque
no-op). Other op kinds throw `ReducerError.malformedOp` with reason
`"Phase 2c implements this op"`. Phase 2c (`operation-log-setter-wiring-impl`)
implements the remaining ops when its own typed-view setter wiring exercises
them.

#### Tests

- New `Tests/OOXMLSwiftTests/OperationReducerTests.swift` — 13 XCTestCase
  methods pinning the spec scenarios:
  `testMaterialize_pureFunction`, `testMaterialize_doesNotMutateBase`,
  `testMaterialize_appliesSetText`, `testState_indexZeroReturnsBaseUnchanged`,
  `testState_indexEqualToCountIsLatest`, `testState_timestampFilters`,
  `testState_outOfRangeIndexThrows`, `testUndo_setTextReverts`,
  `testUndo_unsupportedOpThrows`, `testRedo_restoresOriginalOpEffect`,
  `testBlame_returnsMostRecentTouchingOp`, `testCache_tailReplayOnHit`,
  `testReducerError_elementNotFoundOnMissingTarget`. All GREEN from first
  build.
- Full ooxml-swift suite: 979 tests / 1 skipped (`.note` baseline) /
  0 failures (v0.31.3 baseline was 966 → +13 new tests, no regressions).

#### Out of scope (deferred)

- Typed-view setter wiring (Paragraph/Run/Table setters emit ops automatically)
  — Phase 2c, change `operation-log-setter-wiring-impl`.
- Sidecar `<docx>.snapshot.json` persistence — Phase 2c.
- Phase 2b apply scope expansion to insert/remove ops, table cell ops, run
  format, bookmarks, comments — Phase 2c.
- v0.32.0 GA tag — waits until `operation-log-setter-wiring-impl` archives.

## [0.31.3] - 2026-05-07

### Added — OpLog scaffold (Phase 2a — tasks 3.1-3.8)

Phase 2a of `word-aligned-state-sync`: data structures for the operation log
that Phase 2b (reducer) and Phase 2c (typed-view setter wiring + sidecar
persistence) build on. Spectra change `operation-log-scaffold-impl`. Ships
as v0.31.3 (additive minor patch); v0.32.0 GA tag waits for the full Phase 2
bundle (2a + 2b + 2c) to land.

**Zero behavioral risk on existing surface** — every type added lives in a
NEW module directory (`Sources/OOXMLSwift/OpLog/`) mirroring the existing
`Tree/` layout. No existing source file is modified.

#### What landed

- `Operation` enum (`OpLog/Operation.swift`) — 21 cases covering the full
  Phase 2 mutation surface: 16 element-level (insertParagraphAfter/Before,
  removeParagraph, setText, setParagraphStyle, insertTable, removeTable,
  setCellText, insertRun, setRunFormat, insertBookmark, insertComment, undo,
  redo, batchBegin, batchEnd) + 4 tree-node-level fallback (insertNode,
  removeNode, updateAttribute, moveNode) + 1 forward-compat fallback
  (`unknown(opType:payload:)` preserves any unrecognized op_type byte-equal
  through encode → decode → encode cycles).
- Payload value types (`ParagraphPayload`, `TablePayload`, `RunPayload`,
  `RunFormatPayload`) — minimal field sets needed by the typed-setter ops.
  Future formatting fields are additive (decode-tolerance handles missing
  fields).
- `JSONValue` indirect enum — Equatable + Sendable + Codable representation
  of arbitrary JSON, used as the `unknown` op's payload type. Preserves
  forward-compat without resorting to `[String: Any]`.
- `ElementID` value type (`OpLog/ElementID.swift`) — byte-aligned with
  `XmlNode.stableID` format. Three initializers: `init?(node:)` walks the
  priority chain (`w14:paraId` → `w:bookmarkId` → `w:id` → `r:id` →
  `w14:textId` → `libraryUUID` → nil), `init(libraryUUID:)`, and
  `init(rawString:)` for JSONL decoding.
- `OperationLog` value type (`OpLog/OperationLog.swift`) — append-only via
  `private(set) entries`, with `append(_:source:opID:at:)` and
  `batch(_:label:_:)` mutating methods. The batch helper sandwiches body
  appends in `batchBegin(label:)` / `batchEnd` markers; rollback is NOT a
  data-structure concern (Phase 2b reducer territory).
- `LogEntry` and `OpSource` (in `OperationLog.swift`) — per-entry metadata
  carrying `opID: UUID` (v4), `source` (`.swift` / `.word`), and
  `timestamp: Date`.
- JSONL serialization (`OpLog/OperationLog+JSONL.swift`) —
  `OperationLog.encodeJSONL() -> Data` / `decodeJSONL(_:) throws ->
  OperationLog`. One JSON object per line, separated by Unix LF, with four
  required discriminator fields (`op_id`, `ts`, `source`, `op_type`) in
  fixed order, op-specific fields next in declaration order, and
  unknown-op payload keys merged sorted lexicographically. Custom Codable
  for `Operation` and `LogEntry` co-located here (auto-synth doesn't apply
  to enums with associated-value cases).
- `OperationLogJSONLError.malformedLine(lineIndex:)` — typed error thrown
  when a line lacks any of the four required discriminator fields.

#### Tests

- `OperationLogTests` — 9 tests covering Operation case construction +
  pattern match, ElementID derivation (paraId / libraryUUID / nil),
  OperationLog append + batch, JSONL round-trip on known ops, JSONL
  forward-compat on unknown op_type, and bonus malformed-line throws.
- ooxml-swift suite: **966 tests pass** / 1 skipped (pre-existing `.note`
  skip) / 0 failures (v0.31.2 baseline 957 + 9 new = 966).
- Downstream regression gate: che-word-mcp **297 tests pass** / 9 skipped /
  0 failures against v0.31.3 (zero risk; new module, no existing code
  modified).

#### Out of scope (deferred follow-up Spectra changes)

- OperationReducer / replay / time-travel / undo-redo logic
  (`word-aligned-state-sync` tasks 3.9-3.14) — follow-up
  `operation-reducer-impl`.
- Typed-view setter wiring to op log (task 3.15) — follow-up
  `operation-log-setter-wiring-impl`.
- Sidecar file management (`<docx>.oplog.jsonl` + `<docx>.snapshot.json`,
  task 3.16) — same follow-up.
- v0.32.0 GA tag (task 3.17) — waits for the Phase 2 bundle (2a + 2b + 2c)
  to ship together.

## [0.31.2] - 2026-05-07

### Added — Reader xmlTrees + opt-in tree-backed wiring (Phase 1 task 2.6)

`DocxReader` now builds the lossless `XmlTree` for every primary OOXML part it
loads, alongside the existing typed model. New opt-in mode wires body-level
`Paragraph` and `Table` typed values to their corresponding `<w:p>` / `<w:tbl>`
xmlNode so Phase 2's op log can address Reader-produced documents by
`ElementID`. Spectra change `reader-tree-loading-impl`. Implements
`word-aligned-state-sync` Phase 1 task 2.6.

#### What landed

- `WordDocument.xmlTrees: [String: XmlTree]` — public read-only stored property
  keyed by OOXML part path. Internally settable so `DocxReader` populates it.
- `WordDocument.partTree(at: String) -> XmlTree?` — convenience accessor.
- `DocxReader.read(from: URL, wireTreeBackedViews: Bool = false)` — new
  defaulted parameter. The existing `DocxReader.read(from: url)` call form
  compiles unchanged.
- xmlTrees population covers: `word/document.xml`, `word/styles.xml`,
  `word/numbering.xml`, `word/settings.xml` (newly loaded — Reader did not
  consume this part before this release), `word/comments.xml`,
  `word/footnotes.xml`, `word/endnotes.xml`, every `word/header*.xml`, every
  `word/footer*.xml`. Relationship parts (`*.rels`, `[Content_Types].xml`)
  are intentionally out of scope.
- When `wireTreeBackedViews: true`, after the typed model is constructed,
  Reader walks the `<w:body>` direct children of the loaded document tree
  and position-matches against `body.children`. Each body-level Paragraph and
  Table gets `xmlNode` set to its source-position-matched element. Nested
  structure (cells, runs) auto-propagates via the v0.31.1 mode-aware computed
  accessors at access time — no additional Reader-side wiring needed.

#### Default behavior preserved

`DocxReader.read(from: url)` (no `wireTreeBackedViews:` argument) keeps every
Reader-produced typed value detached, byte-equivalent to v0.31.1. che-word-mcp
call sites (which do not pass the new parameter) hit this default-mode path,
so the 297-test regression gate continues to validate that `xmlTrees`
population does not leak into observable behavior.

#### Updated `WordDocument.Equatable` doc comment

The existing manual `WordDocument` `==` already used inclusion-list semantics
(implicitly excluding `preservedArchive` and `modifiedParts`). The doc comment
is updated to call out that `xmlTrees` is also intentionally excluded.

#### Tests

- `ReaderTreeLoadingTests` — 7 tests pinning xmlTrees population, partTree
  accessor behavior, WordDocument equality ignoring xmlTrees, default-mode
  detached-typed-view preservation, and opt-in wireTreeBackedViews behavior
  for body Paragraphs and body Tables.
- Total ooxml-swift: **957 tests pass**, 1 skipped (pre-existing `.note`
  fixture skip), 0 failures (v0.31.1 baseline 950 + 7 new = 957).
- Downstream regression gate: che-word-mcp **297 tests pass** / 9 skipped /
  0 failures against v0.31.2.

#### Out of scope (deferred follow-up changes)

- Wiring nested typed views in Reader — propagates from body-level wiring via
  v0.31.1 mode-aware computed accessors (no Reader-side code needed).
- Wiring header / footer / footnote / endnote / comment typed values to
  their xmlNodes — separate follow-up `header-footer-tree-wiring-impl`.
- `customXml/*.xml` parts in `xmlTrees` — separate follow-up if needed.
- Replacing legacy `XMLDocument` parser path with tree-walking — Phase 5 of
  `word-aligned-state-sync` (target ooxml-swift v1.0.0).
- Op-log routing on Reader-produced typed views — Phase 2 of
  `word-aligned-state-sync` (target ooxml-swift v0.32.0).
- Per-parser unknown-child preservation (`word-aligned-state-sync` task 2.7)
  and revision tree round-trip (tasks 2.8-2.10) — separate follow-ups
  `reader-unknown-child-coverage-impl` and `reader-revision-tree-impl`.

## [0.31.1] - 2026-05-07

### Added — Phase 1 sibling typed views become tree projections

Continues the tree-backed view refactor started in v0.31.0 (Spectra change
`paragraph-tree-projection-impl`). Applies the same pattern to the remaining
typed views in scope for `word-aligned-state-sync` Phase 1 tasks 2.2 + 2.3 +
2.4 (Spectra change `sibling-types-tree-projection-impl`). Public API surface
preserved as a strict superset — no rename, no signature change, no removal.

#### What landed

- `Run(xmlNode: XmlNode)` constructor + `run.id: String?` computed property +
  mode-aware `text` getter (concatenates `<w:t>` direct children) and setter
  (Phase 1 stub: replaces the `<w:t>` children with one new `<w:t>X</w:t>`,
  preserving `<w:rPr>` / `<w:tab>` / `<w:br>` / `<w:drawing>` siblings; calls
  `markDirty()`). `properties` is mode-aware computed (tree-backed returns
  `RunProperties()` Phase 1 stub; `<w:rPr>` parsing arrives in Phase 2).
- `Table(xmlNode:)`, `TableRow(xmlNode:)`, `TableCell(xmlNode:)` constructors
  on all three structs in `Table.swift`. `id: String?` computed on each.
  Tree-backed accessors: `Table.rows` walks `<w:tr>` children, `TableRow.cells`
  walks `<w:tc>` children, `TableCell.paragraphs` walks `<w:p>` children
  returning the v0.31.0 tree-backed `Paragraph(xmlNode:)`,
  `TableCell.nestedTables` walks `<w:tbl>` children. Setters are Phase 1
  ghost-writes to legacy buffers (Phase 2 op log will route them properly).
- `SectionProperties(xmlNode:)` constructor + `id: String?` computed property.
  **Phase 1 stub**: tree-backed mode is identity-only — the 12+ structured
  fields (`pageSize`, `pageMargins`, `orientation`, `columns`, `docGrid`,
  `headerReferences`, `footerReferences`, `lineNumbers`, `verticalAlignment`,
  `pageNumberFormat`, `pageNumberStartValue`, `titlePageDistinct`,
  `sectionBreakType`) remain as legacy stored properties. Reads return the
  `SectionProperties()` defaults. Full tree-walking parsers for these fields
  arrive in the follow-up change `section-properties-tree-walking-impl`.

#### Changed — identity-based `Equatable` for all five sibling types

Auto-synthesized `Equatable` replaced with mode-aware implementations matching
the pattern in `Paragraph` (v0.31.0):

- Both tree-backed → identity equality on the wrapped `xmlNode` (`===`)
- Both detached → content equality across all legacy stored fields
- Mixed (one tree-backed, one detached) → always `false`

#### Tests

- `RunTreeProjectionTests` — 8 tests pinning Run constructor, id derivation,
  text concatenation, setter sibling-preservation + dirty flag, identity
  equality, legacy detached compatibility.
- `TableTreeProjectionTests` — 9 tests pinning all three Table constructors,
  id derivation, tree-walking rows/cells/paragraphs, identity equality.
- `SectionPropertiesTreeProjectionTests` — 5 tests pinning constructor, id
  fallback, identity equality, **Phase 1 stub default-field behavior**,
  legacy detached compatibility.
- Total ooxml-swift: **950 tests pass**, 1 skipped (pre-existing `.note`
  fixture skip), 0 failures (v0.31.0 baseline 928 + 22 new = 950).
- Downstream regression gate: che-word-mcp **297 tests pass** / 9 skipped /
  0 failures against v0.31.1.

#### Out of scope (deferred follow-up changes)

- `Settings` refactor (`word-aligned-state-sync` Phase 1 task 2.5) — no
  `Settings` struct exists in the codebase; settings handling lives inside
  `Document.swift`. Follow-up change `settings-extraction-impl` extracts the
  struct first; then `settings-tree-projection-impl` applies the pattern.
- Full SectionProperties tree-walking parsers (12+ structured fields) —
  follow-up change `section-properties-tree-walking-impl`.
- `DocxReader` rewiring to produce tree-backed values — task 2.6 of
  `word-aligned-state-sync`, separate change.
- Op-log routing on setters — Phase 2 of `word-aligned-state-sync`, target
  ooxml-swift v0.32.0.

## [0.31.0] - 2026-05-07

### Added — Phase 1 (partial) of word-aligned-state-sync: tree-backed `Paragraph` view

Tree-backed `Paragraph` view over the lossless `XmlNode` DOM landed in v0.30.0
(Spectra change `paragraph-tree-projection-impl`, which is the production-code
half of `word-aligned-state-sync` Phase 1 task 2.1). Public Paragraph API is
preserved as a strict superset — no rename, no signature change, no removal.

#### What landed

- `Paragraph(xmlNode: XmlNode)` — new constructor. Wraps an existing `<w:p>`
  xmlNode so getters walk the tree and setters mutate it directly. Co-exists
  with the legacy `Paragraph(runs:, properties:)` constructor that produces
  detached paragraphs (Reader still produces detached paragraphs in this
  release; tree-backed paragraphs are opt-in for downstream library code).
- `paragraph.id: String?` — new computed property. Returns `xmlNode.stableID`
  (e.g. `"w14:paraId=0ABC1234"`) when the wrapped node has any OOXML stable
  ID; falls back to `"lib:<UUID>"` when only `libraryUUID` is set; returns
  `nil` for detached paragraphs.
- `paragraph.text` — new computed property with mode-aware getter and setter.
  Tree-backed getter concatenates `<w:t>` content from `<w:r>` children at
  every access (no caching). Tree-backed setter (Phase 1 stub) replaces the
  wrapped xmlNode's children with one new `<w:r><w:t>X</w:t></w:r>` element
  and calls `markDirty()`. Detached mode replaces `_legacyRuns` with a
  single `Run(text: …)`.
- `paragraph.runs` — converted from stored to mode-aware computed. Tree-backed
  getter returns one `Run` per `<w:r>` child; detached getter returns the
  legacy stored buffer. Setter writes to the legacy buffer in both modes
  (tree-backed setter is a "ghost write" until Phase 2's op-log routing).

#### Changed — identity-based `Equatable` for tree-backed paragraphs

Auto-synthesized `Equatable` replaced with a mode-aware implementation:
- Both tree-backed → identity equality on the wrapped `xmlNode` reference (`===`).
- Both detached → content equality across all legacy stored fields (preserves
  pre-v0.31 auto-synthesized behavior che-word-mcp's 297 tests depend on).
- Mixed (one tree-backed, one detached) → always `false`.

#### Tests

- `ParagraphTreeProjectionTests` — 9 tests exercising the new API surface
  (constructor, id derivation, libraryUUID fallback, tree-walking getters,
  tree-mutating setter, dirty-flag flip, identity equality). Originally landed
  as a `#if false`-gated RED scaffold in commit `c97de51` (2026-05-06); this
  release lifts the gate and the tests pass GREEN against the new
  implementation.
- Total ooxml-swift: **928 tests pass**, 1 skipped (pre-existing `.note`
  fixture skip), 0 failures.
- Downstream regression gate: che-word-mcp **297 tests pass**, 9 skipped, 0
  failures — public Paragraph API surface is preserved byte-equivalent.

#### Out of scope (deferred to sibling Phase 1 tasks)

- `Run`, `Table`, `TableRow`, `TableCell`, `SectionProperties`, `Settings`
  remain stored-property structs; `word-aligned-state-sync` Phase 1 tasks
  2.2-2.5 refactor those siblings using the same pattern this change
  establishes.
- Reader continues to produce detached paragraphs. Tree-backed paragraphs
  arrive when the Reader is rewired in a later Phase 1 task.
- Phase 2 of `word-aligned-state-sync` (target ooxml-swift v0.32.0) replaces
  the Phase 1 stub setter with op-log routing that preserves run formatting
  via `setText` operations. Phase 1 explicitly accepts the destructive
  behavior (formatting on existing runs is lost).

## [0.30.0] - 2026-05-05

### Added — Phase 0 of word-aligned-state-sync (`Tree/` module, internal-only)

Lossless `XmlNode` DOM and round-trip IO for the upcoming event-sourced architecture (Spectra change `word-aligned-state-sync`). All additions live under a new `Sources/OOXMLSwift/Tree/` module; existing typed model (`DocxReader` / `DocxWriter` / `Paragraph` / `Run` / `Table` / `SectionProperties`) is unchanged. v0.30.0 is **purely additive** — no consumer-visible behavior change versus v0.27.0.

#### Why version jump v0.27 → v0.30

Phase 0 of `word-aligned-state-sync` bumps to v0.30.x to leave room for v0.28 / v0.29 patches on the typed-model line if needed during the migration. v0.30+ marks the start of the tree-backed era (typed model still works the same; Tree/ is opt-in for downstream library code only). v1.0 will land when Phases 1–9 complete and the typed model becomes a thin projection over the tree.

#### What landed

- `XmlNode` — generic class representing every well-formed OOXML element / text / comment / processing-instruction node. Preserves namespace prefix decisions, ordered attributes, ordered children (mixed content included), and original byte ranges.
- `XmlAttribute` — value type carrying `(prefix, localName, value)` plus `isRsidNoise` / `isNamespaceDeclaration` predicates used by the fingerprint path.
- `XmlTree` — root container holding the parsed root node plus the source bytes (so the writer can copy clean sub-trees verbatim).
- `XmlTreeReader.parse(_ data: Data) -> XmlTree` — pure-Swift incremental parser. No `libxml2`, no `Foundation.XMLDocument`. Records `sourceRange` per node.
- `XmlTreeWriter.serialize(_ tree: XmlTree) -> Data` — emits clean nodes from `sourceBytes[sourceRange]` verbatim; dirty nodes re-serialize from typed fields.
- `XmlNode.normalizedFingerprint() -> String` — SHA-256 hex of a comparison-stable canonical form. Drops rsid attributes (`w:rsidR/RPr/P/RDefault/Sect/Tr`) and namespace declarations; sorts attributes; uses `(namespaceURI, localName)` for element identity so prefix variants on the same NS URI fingerprint equal. Children stay in source order (OOXML order is semantic).
- `XmlNode.stableID` — derives a stable identity from `w14:paraId` / `w:bookmarkId` / `w:id` / `r:id` / `w14:textId`.

#### Tests

- `TreeRoundTripGoldenTests` — 12 cases exercising self-closing forms, mixed content, entity encoding, CJK, rsids list, comments / PIs, mutation invalidates source range, stable-ID derivation.
- `TreeRoundTripCorpusTests` — 4 byte-equal round-trip cases on the **golden corpus** (`multi-section-document`, `vml-rich`, `cjk-settings`, `comment-anchored`) generated by `CorpusFixtureBuilder`.
- `XmlNodeFingerprintTests` — 8 cases proving rsid-only differences fingerprint equal, prefix-variant equality, attribute-order tolerance, content / paraId / child-order differences fingerprint unequal, preserved whitespace stays semantic.
- Total: **882 tests pass**, 1 skipped (existing skip predates this change), 0 failures.

#### Why this matters

Sets up Phase 1 (typed views become tree projections) without disturbing v0.27.x consumers. Once Phase 1 lands the `Paragraph` / `Run` / `Table` / `SectionProperties` types become read-views over the shared tree and op-emitters on mutation; no MCP API change. See `docs/swift-as-document-source.md` and `openspec/changes/word-aligned-state-sync/` (in `PsychQuant/macdoc`) for the full migration plan and the `.mdocx` DSL design that arrives in Phase 7.

## [0.27.0] - 2026-05-05

### Fixed — `replaceText` no longer drops Runs carrying only `rawElements` ([#217](https://github.com/PsychQuant/ooxml-swift/issues/217), [<private-repo>#20](<private-repo>))

`TextReplacementEngine.applyOneReplacement`'s multi-run path removed every "text run" strictly between the start and end run of a match. The `isTextRun` predicate (`rawXML == nil && drawing == nil`) returned `true` for an empty-text Run shaped like `<w:r><w:rPr>…</w:rPr><w:commentReference w:id="N"/></w:r>` because such a Run carries the `commentReference` element through `rawElements`, not `rawXML`.

Effect on the document docx: replacing "適應性" → "配適度" caused the `<w:r><w:commentReference w:id="23"/></w:r>` Run that sat between "適應性" and "，本研究…" to be silently deleted, breaking the comment-marker triplet (`commentRangeStart` + `commentRangeEnd` present, `commentReference` missing). Word's strict OOXML validator rejected the resulting docx with "the file is corrupt and cannot be opened."

#### Fix

`applyOneReplacement` now treats a Run as deletable only when `isTextRun(r) == true` AND `r.rawElements` is nil-or-empty. Runs carrying any `rawElements` payload (`commentReference`, `bookmarkStart`/`End`, `smartTag` legacy carrier, vendor extensions captured under `rawElements`, …) survive the multi-run remove pass.

`isTextRun` and `flattenRuns` are unchanged — searchability of Runs that carry both text AND `rawElements` (rare in practice) is preserved.

#### Backward compatibility

- ✅ Public API unchanged
- ✅ Single-run replacements unaffected
- ✅ Existing 879 tests unchanged behaviour

#### Tests added

- `TextReplacementEngineTests.testReplaceMultiRunPreservesCommentReferenceRun` — RED test that reproduces the issue (multi-run match with `<w:commentReference>` Run in the gap → asserts Run survives and `rawElements` payload intact).
- `TextReplacementEngineTests.testReplaceSingleRunWithAdjacentRawElementsRunIntact` — guard test ensuring single-run path doesn't regress in the future.

## [0.26.0] - 2026-05-04

### Fixed — `rawChildren` placement extends rPr canonical order to vendor + late-typed elements ([#213 follow-up](https://github.com/PsychQuant/ooxml-swift/issues/213))

v0.25.0 fixed `RunProperties.toXML()` typed-emit ordering, but `rawChildren` (parser-captured XML for elements not yet typed-extracted: `bCs`, `webHidden`, `iCs`, `vanish`, `dstrike`, `caps`, `smallCaps`, plus vendor extensions like `w14:ligatures`) were still appended unconditionally at the tail of `<w:rPr>`. On the document docx (<private-repo>#20) this left **417 residual violations** — `bCs` (canonical pos 4) and `webHidden` (pos 18) emitted after `sz`/`color`/`lang`, still potentially within Word's tolerance but unnecessarily fragile.

#### Fix

Generalised the v0.25.0 reorder via a positional emit pipeline:

1. Static `canonicalRPrPosition` table maps every CT_RPr child localName (39 named children + `rPrChange`) to its ECMA-376 §17.3.2.28 schema position.
2. Each typed emit (rStyle, rFonts, b, i, color, sz, lang, …) now calls `add(pos:xml:)` with its canonical position rather than relying on insertion order.
3. Each `rawChildren` element is looked up by `localName` in the canonical table; known elements slot at their schema position (e.g. `bCs` → 4, `webHidden` → 18); unknown vendor extensions go to a tail position **before** any `rPrChange` (which always lands at the absolute end per CT_RPr).
4. Stable sort by canonical position; same-position ties preserve API call order.

#### Side fix — `CharacterSpacing` decomposition

`CharacterSpacing` previously emitted as a monolithic block (`<w:spacing/>` + `<w:position/>` + `<w:kern/>`) that internally used spacing→position→kern order. That sub-sequence violated CT_RPr's spacing(20) → kern(22) → position(23) order. v0.26.0 inline-decomposes the struct in `RunProperties.toXML()` so each sub-element lands at its canonical slot. `CharacterSpacing.toXML()` itself remains for other call sites (TOC fields etc.) but `RunProperties` no longer routes through it.

#### Backward compatibility

- ✅ `RunProperties` struct fields unchanged
- ✅ `RawElement` API unchanged (still `name` + `xml`)
- ✅ `CharacterSpacing.toXML()` unchanged (still callable for other sites)
- ✅ Public API source-compatible
- ✅ OOXML rendering is order-independent — visual output unchanged

#### Tests added

- `RunTests.testRunPropertiesBCsRawChildEmittedBeforeI`
- `RunTests.testRunPropertiesWebHiddenRawChildEmittedBeforeColor`
- `RunTests.testRunPropertiesUnknownVendorExtensionEmittedAtTail`
- `RunTests.testRunPropertiesMultipleRawChildrenAllSlotted` (mixed bag — bCs / iCs / webHidden / w14:ligatures all interleaved)
- `RunTests.testRunPropertiesRPrChangeStaysAtTail`

Full suite: **879 tests, 0 failures, 1 established skip** — no regression versus v0.25.0's 874.

## [0.25.0] - 2026-05-04

### Fixed — `<w:rPr>` child element order violates ECMA-376 CT_RPr ([#213](https://github.com/PsychQuant/ooxml-swift/issues/213))

`RunProperties.toXML()` previously emitted children in struct declaration order, which placed `w:rFonts` (canonical position 2) AFTER `w:b/i/u/strike/sz/szCs` (positions 3, 5, 27, 9, 24, 25), and similarly inverted `w:noProof` (15) / `w:kern` (22) / `w:vertAlign` (32) / `w:lang` (36) relative to neighboring siblings. macOS Word's strict OOXML validator rejected docx files when the violation rate climbed above ~10%.

#### Impact

Discovered downstream during document rescue (`<private-repo>#20`): v0.22+ rescue outputs hit a 65% violation rate (4341 of 6675 `<w:rPr>` blocks out of order) and were completely refused by macOS Word — "Word 嘗試開啟此檔案時發生錯誤" dialog with no recovery path. The 4/27 rescue (using v0.21.x) had only 2% violations and Word accepted it with a recovery prompt; v0.22+ pushed past the threshold.

#### Fix

Reordered the `parts.append(...)` calls in `RunProperties.toXML()` to emit children in ECMA-376 §17.3.2.28 canonical sequence. `RunProperties` struct fields and public API are unchanged — Equatable, init signatures, and field declaration order all preserved. Only the internal emit order changed.

Canonical sequence emitted (subset present in this struct):

```
1.  rStyle      19. color           27. u
2.  rFonts      20-23. character    28. effect (TextEffect)
3.  b               Spacing block   32. vertAlign
5.  i               (spacing/kern/  36. lang
9.  strike          position)       last. rawChildren
15. noProof     22. kern (typed)
                24/25. sz/szCs
                26. highlight
```

`rawChildren` (vendor extensions, `<w:rPrChange>`) continue to append last.

#### Tests added

- `RunTests.testRunPropertiesEmitsChildrenInCanonicalOrder` — constructs a RunProperties with 13 fields spanning the canonical sequence, regex-extracts emitted child element names, asserts each adjacent pair is in canonical order
- `RunTests.testRunPropertiesRStyleFirstAndLangLastAmongTyped` — guards rStyle-first / lang-after-typed invariants
- `RunTests.testRunPropertiesRFontsBeforeSizeAndBold` — guards the specific regression shape (`rFonts` after `b`/`sz`) that broke 4341/6675 document rPr blocks

Full suite: 874 tests, 0 failures, 1 established skip — no regression.

## [0.24.0] - 2026-05-04

### Added — Cross-document OMath splice ([#211](https://github.com/PsychQuant/ooxml-swift/issues/211))

New public API on `WordDocument` for verbatim copy of `<m:oMath>` XML blocks between paragraphs across two `WordDocument` instances. Unblocks document-rescue use cases (<private-repo>#15 / #17) where 522 inline OMath blocks were lost during prior image-insertion pipelines and need to be restored from a clean baseline document into a working document.

#### API surface

```swift
public enum OMathSplicePosition {
    case atStart
    case atEnd
    case afterText(_ anchor: String, instance: Int = 1, options: AnchorLookupOptions = AnchorLookupOptions())
    case beforeText(_ anchor: String, instance: Int = 1, options: AnchorLookupOptions = AnchorLookupOptions())
}

public enum OMathSpliceRpRMode {
    case full        // verbatim copy from source Run rPr (default)
    case omathOnly   // whitelist: rFonts/sz/lang/bold/italic only
    case discard     // empty rPr
}

public enum OMathSpliceNamespacePolicy {
    case strict      // throw on any prefix or URI mismatch
    case lenient     // accept prefix mismatch (default); throw only on URI mismatch
}

extension WordDocument {
    @discardableResult
    public mutating func spliceOMath(
        from sourceParagraph: Paragraph,
        toBodyParagraphIndex: Int,
        position: OMathSplicePosition,
        omathIndex: Int = 0,
        rPrMode: OMathSpliceRpRMode = .full,
        namespacePolicy: OMathSpliceNamespacePolicy = .lenient
    ) throws -> Int

    @discardableResult
    public mutating func spliceParagraphOMath(
        from sourceParagraph: Paragraph,
        toBodyParagraphIndex: Int,
        rPrMode: OMathSpliceRpRMode = .full,
        namespacePolicy: OMathSpliceNamespacePolicy = .lenient
    ) throws -> Int
}
```

#### Design highlights (per Spectra change `cross-document-omath-splice`)

- **Carrier preservation on extraction**: source's `Run.rawXML` OMath stays in `Run.rawXML` semantics; source's direct-child `unrecognizedChildren` OMath stays in direct-child semantics on target. Round-trip through `DocxWriter.write` + `DocxReader.read` may transition inline-Run OMath into `unrecognizedChildren` (existing `Run.toXML()` emits `rawXML` verbatim without `<w:r>` wrapper) — content is preserved regardless of carrier.
- **Joint document-order index for `omathIndex`**: when source paragraph contains OMath in both carriers, `omathIndex` references "Nth OMath in source-document order" via `position` joint sort.
- **Mid-paragraph splice via anchor-Run split**: `.afterText` / `.beforeText` resolving inside or across runs splits the relevant run at the anchor boundary; OMath Run is inserted between segments. All segments share the original run's `position` value — relies on `Paragraph.toXML`'s stable sort to retain insertion order. Does not touch the other 12 position-indexed paragraph carriers (isolated blast radius vs. position-renumber alternative).
- **Namespace lenient default**: `.lenient` accepts prefix mismatch (e.g., source `mml:` + target `m:` both pointing to the standard OMML URI) by splicing the source XML verbatim; ECMA-376 allows mixed prefixes within one document. URI mismatch (rare; vendor-extension namespaces) always throws regardless of policy.
- **`xmlns` injection on extraction**: extracted OMath rawXML is augmented with `xmlns:<prefix>="..."` if the source XML didn't carry the declaration locally (Foundation's `XMLElement.xmlString` may not propagate inherited declarations from parent `<w:p>` / `<w:document>`).

#### Tests

`Tests/OOXMLSwiftTests/OMathSpliceTests.swift` — 14 test cases covering all 8 spec requirements:

- single-OMath splice via `Run.rawXML` carrier
- direct-child OMath splice preserving `unrecognizedChildren` carrier
- error taxonomy (sourceHasNoOMath / omathIndexOutOfRange / targetParagraphOutOfRange / anchorNotFound)
- mid-paragraph anchor split (single-run + cross-run anchors)
- rPr propagation modes (`.full` / `.discard`)
- namespace policy (`.lenient` accepts prefix mismatch; `.strict` rejects)
- paragraph-level batch splice (3 OMath splice in source order via auto-derived context anchors)
- round-trip OMath content preservation across `DocxWriter.write` + `DocxReader.read`
- no regression on pre-existing OMath in target paragraph

Full suite: 871 tests, 0 failures, 1 pre-existing skip.

#### Spec artifacts

- `openspec/changes/cross-document-omath-splice/proposal.md`
- `openspec/changes/cross-document-omath-splice/design.md` (6 design decisions with Pros/Cons trade-off tables)
- `openspec/changes/cross-document-omath-splice/specs/omath-splice/spec.md` (8 requirements / 17 scenarios)
- `openspec/changes/cross-document-omath-splice/tasks.md` (44 tasks / 9 stages)

#### Out of scope (deferred)

- LaTeX-to-structured-OMML conversion (existing `MathComponent` AST handles the API-built path)
- Document-level batch (`spliceAllOMath` across entire WordDocument) — paragraph matching kept in caller layer
- Splice into headers / footers / footnotes / endnotes (body paragraphs only in v0.1)
- Auto-rewrite of namespace prefix for `.lenient` mode (verbatim copy preserves source XML)

## [0.22.1] - 2026-05-03

### Fixed — `Paragraph.getText()` divergence from `flattenedDisplayText()` ([che-word-mcp#272](https://github.com/PsychQuant/che-word-mcp/issues/272) / [#210](https://github.com/PsychQuant/ooxml-swift/issues/210))

`Paragraph.getText()` was a legacy 2024-era implementation that only joined `runs.map { $0.text }` + `hyperlink.text`, missing every walker enhancement that landed in `flattenedDisplayText()` over the #85 / #92 / #99 / #100 / #101 / #102 / #103 cluster. `che-word-mcp Server.swift:10310` calls `getText()` for `search_text` results, so callers couldn't grep for inline math symbols (α / β / γ / θ / λ / t) — silent zero gaps in match positions.

#### Fix

Collapsed `getText()` body to `return flattenedDisplayText()`. Two paths now identical. All callers (current and future) of either method see consistent text including:

- Direct-child OMML in `unrecognizedChildren` (Pandoc display math)
- Per-run OMath `visibleText` embedded in `Run.rawXML`
- Field codes (`<w:fldSimple>`) and alternate-content fallback runs
- Content controls (`<w:sdt>`)

Callers who specifically want runs-only text (no OMath, no hyperlinks) should call `runs.map { $0.text }.joined()` directly rather than the legacy pre-#43 behavior.

#### Tests

- `Issue43GetTextDelegatesToFlattenedDisplayTextTests` — 4 tests using real Word OOXML fixture (`DocxReader.parseParagraph` round-trip with empty `<w:r><w:t></w:t></w:r>` wrappers around `<m:oMath>` direct child, NOT synthetic `Paragraph(text:)` per #93 release-note lesson)
- Full suite: 852 tests, 0 failures, 1 pre-existing skip — no regressions

#### Library design lesson

The cluster fixes (#85 / #92 / #99-#103) all landed in `flattenedDisplayText()`, leaving `getText()` as a silent legacy alias. Two-path divergence with subtly different OMath semantics is the foot-gun. This release collapses the divergence at the source so `flattenedDisplayText()` becomes the canonical contract; future similar issues should also delegate to the same path.

#### Downstream impact (transitive)

- `che-word-mcp__search_text` auto-benefits via Package.resolved bump (no MCP source changes)
- `<private-repo>#6` (document 30 inline math symbols) unblocked from automation

#### Release verification

PR [#44](https://github.com/PsychQuant/ooxml-swift/pull/44) merged 2026-05-03T04:58:08Z (commit `f472563`). Full IDD pipeline ran via `/idd-all #210 --cwd` (cross-repo orchestration from a document-editing session in 0821 <name>).

## [0.22.0] - 2026-05-02

Math-script-insensitive anchor lookup. See [GitHub release notes](https://github.com/PsychQuant/ooxml-swift/releases/tag/v0.22.0). (CHANGELOG entry omitted at release time; this stub maintains version-row continuity.)

## [0.21.11] - 2026-05-01

### Added — Bilateral mirror coverage for direct-child OMML across 4 wrapper positions ([cluster fix che-word-mcp #99 / #100 / #101 / #102 / #103](https://github.com/PsychQuant/che-word-mcp/issues/99))

Spectra change `flatten-replace-omml-bilateral-coverage`. Closes the post-#92 verify findings (DA-1..DA-5) cluster.

#### Read side (`Paragraph.flattenedDisplayText`)

`flattenedDisplayText` now walks direct-child OMML (`<m:oMath>` / `<m:oMathPara>` not wrapped in `<w:r>`) at all 4 wrapper positions:

- Position 1 (`<w:p>` direct child) — Pandoc `$$...$$` display math (#99)
- Position 2 (`<w:hyperlink>` direct child) — LaTeX→docx hyperlink-wrapped math (#100)
- Position 3 (`<mc:Fallback>` direct child) — Office.js fallback emit (#101)
- Position 4 nested (e.g. `<w:hyperlink><w:fldSimple>...<m:oMath>` nested wrapper) (#102)

Source XML position determines emission order at the paragraph level (Decision 6). New private helpers in `InsertLocation.swift`: `flattenRunsAndDirectChildOMML`, `flattenHyperlinkChildren`, `extractDirectChildOMMLFromAlternateContentFallback`. Existing `flattenRunsWithOMML` preserved as the fast path for the common (no-direct-OMML) case.

#### Write side (NEW public API `WordDocument.replaceTextWithBoundaryDetection`)

New file `Sources/OOXMLSwift/Models/WordDocument+ReplaceTextWithBoundaryDetection.swift`:

```swift
public mutating func replaceTextWithBoundaryDetection(
    find: String,
    with replacement: String,
    options: ReplaceOptions = ReplaceOptions()
) throws -> ReplaceResult
```

Replacements wholly within `<w:r><w:t>` ranges proceed normally and are counted in `ReplaceResult.replaced(count:)`. Replacements whose match span intersects a direct-child OMML element refuse with informative `ReplaceResult.refusedDueToOMMLBoundary(occurrences: [Occurrence])` carrying `matchSpan: Range<Int>` and `ommlSpans: [Range<Int>]` in flattened-text coordinates. Mixed outcomes (same find appearing both wholly-within and cross-OMML in single call) carried via `ReplaceResult.mixed(replacedCount:, refusedOccurrences:)`.

#### NEW public type — `ReplaceResult`

`Sources/OOXMLSwift/Models/ReplaceResult.swift`. Equatable enum with three cases (`.replaced`, `.refusedDueToOMMLBoundary`, `.mixed`) plus nested `Occurrence` struct. Documented under spec capabilities `ooxml-paragraph-text-mirror` (mirror invariant) and `ooxml-library-design-principles` (Correctness primacy + Human-like operations).

#### Mirror invariant — asymmetric by design

`flattenedDisplayText` and `replaceTextWithBoundaryDetection` walk the **same** wrapper surfaces and detect direct-child OMML at the **same** 4 positions, but diverge on detected OMML — by design:

- Reads include OMML `visibleText` so callers can locate paragraphs containing math
- Writes treat OMML as opaque structural units — replacements crossing OMML refuse rather than mutate

This is principle-driven (`ooxml-library-design-principles`):

1. **Correctness primacy** — refuse > incorrect approximation. Producing structurally valid but semantically incorrect output (e.g. `"see δref X"` from cross-OMML mutation preserving the equation in the middle) violates this principle.
2. **Human-like operations** — operations correspond to actions a human Word user would consciously perform. Silently deleting equations as a side effect of unrelated text replacement violates this principle. Explicit-destructive operations may be implemented in the future via opt-in parameters (e.g. `omml_handling: "drop"`); none ship in this change.

#### Decision 4 — raw passthrough preserved

Direct-child OMML stays in `Paragraph.unrecognizedChildren`, `HyperlinkChild.rawXML(_)`, and `AlternateContent.rawXML`. No parser change. No writer change. Round-trip fidelity unaffected (matrix-pin `testDocumentContentEqualityInvariant` unchanged). Walker reads raw storage on demand using `OMMLParser.parse(xml:).visibleText`.

#### Tests

`Issue99FlattenReplaceOMMLBilateralTests` — 16 tests across 4 sections (fixture sanity / ReplaceResult shape / flatten 4-position coverage / replace boundary detection / mirror invariant / round-trip preservation). Suite: 813 → 829 (+16, 0 failures, 1 pre-existing skip).

#### Documentation

`flattenedDisplayText` docstring refreshed at `InsertLocation.swift:264-266` with explicit reference to the asymmetric mirror invariant and library principles. Closes che-word-mcp #103 (DA-5 docstring sync).

#### Affected MCP tools (transitive via che-word-mcp dep bump pending)

- `replace_text` — gains structured `refusedDueToOMMLBoundary` outcome class (callers must handle the new `ReplaceResult` enum if they use `replaceTextWithBoundaryDetection`; existing `replace_text` flow via `Document.replaceInParagraphSurfaces` private static still returns `Int` and is backward-compatible).
- All `findBodyChildContainingText`-based anchor lookups — gain ability to locate paragraphs containing direct-child OMML at any of the 4 wrapper positions.

## [0.21.10] - 2026-04-30

### Fixed — `FieldParser.parse(paragraph:)` detects canonical 5-run fldChar form ([PsychQuant/che-word-mcp#271](https://github.com/PsychQuant/che-word-mcp/issues/271))

`FieldParser.parse(paragraph:)` (`Sources/OOXMLSwift/Parsing/FieldParser.swift:97-110` pre-fix) only handled the **v2.0.0 baked form** where ALL 5 `<w:r>` elements (begin / instrText / separate / cachedValue / end) live inside ONE `Run.rawXML`. The line-101 guard `rawXML.contains("fldChar")` filtered out the instrText run (whose rawXML has NO fldChar element) when the field was emitted as 5 separate `<w:r>` siblings — the **canonical form** that:

- DocxReader produces after Writer→Reader roundtrip (any `wrapCaptionSequenceFields` output saved and re-opened)
- Native Microsoft Word always emits

Result: `update_all_fields` returned `[:]` (silent no-op) and `list_captions` returned "no SEQ fields found" on docs with valid SEQ fields.

**Form-level vs container-level**: this is a **form-level** coverage gap (baked vs canonical fldChar emission), orthogonal to the recent [PsychQuant/che-word-mcp#268](https://github.com/PsychQuant/che-word-mcp/issues/268) **container-level** fix (`.table` / `.contentControl` recursion). The two address independent walker dimensions and were filed/resolved separately. Surfaced by v3.17.5 verify-with-user-fixture ([ooxml-swift#209](https://github.com/PsychQuant/ooxml-swift/issues/209)) on a document docx where 19 visible SEQ Figure / SEQ Table fields returned 0 detection. Distinct from [#26](https://github.com/PsychQuant/ooxml-swift/issues/26) (paragraph wrapper-path coverage: inline SDT / hyperlink / fieldSimple / alternateContent) which is a third independent gap.

#### Fix

Two-phase scan in `parse(paragraph:)`:

- **Phase 1 (baked form)**: scan runs whose rawXML contains BOTH `"fldChar"` AND `"instrText"` — existing path, used by in-memory `wrapCaptionSequenceFields` output before save.
- **Phase 2 (canonical form fallback)**: when Phase 1 finds nothing, walk runs as a state machine — `idle → seenBegin → seenInstrText → seenSeparate → seenCached → emit on end`. Probes both `Run.rawXML` AND `Run.rawElements` (DocxReader stores unrecognized fldChar/instrText as `RawElement` entries, NOT `rawXML`).

`processParagraph` (`Sources/OOXMLSwift/Models/WordDocument+UpdateAllFields.swift:264-312`) updated to handle canonical-form cached-value rewriting: detects whether the cached run is baked-form (`rawXML.contains("fldChar")`) and routes to the existing regex-based `rewriteCachedResult`, OR canonical-form (dedicated cached run with possibly-nil rawXML, value in `Run.text`) and uses the new `rewriteCanonicalCachedText` helper to splice the new value into the embedded `<w:t>` while preserving `xml:space="preserve"` and `<w:rPr>` siblings, AND updates `Run.text` to keep both surfaces consistent.

#### Sub-fix — P1 rawXML-shadowing (surfaced by 6-AI verify of #104)

The first canonical-branch implementation only updated `Run.text` and trusted the doc-comment claim that "DocxWriter re-serializes Run.text inside `<w:t>`". This is true ONLY when the cached run's `rawXML` is `nil` — `Run.toXML()` short-circuits on non-nil `rawXML` (`Run.swift:246-248`) and never re-emits the typed `text` field. The DocxReader roundtrip path is safe (cached `<w:t>` becomes `Run.text` with `rawXML=nil`), but hand-built fixtures, native Word emit (when read by other code), and any upstream tool preserving raw form would silently no-op the rewrite while `updateAllFields()` reported a populated counter dict — counter / disk content desync. Devil's Advocate confirmed with runtime test during 6-AI verify of #104. Fix: splice the new value into the embedded `<w:t>` (preserves `<w:rPr>` and attributes), AND keep `Run.text` in sync.

#### Test coverage

`Issue104FieldParserCanonicalFormTests` (4 sub-tests):
- `testFieldParserDetectsCanonical5RunSEQAfterRoundTrip` — **primary RED reproducer**: `wrapCaptionSequenceFields` → DocxWriter → DocxReader → `FieldParser.parse` returns 1 ParsedField (pre-fix: 0)
- `testUpdateAllFieldsHandlesCanonical5RunFormAfterRoundTrip` — **end-to-end fix**: same roundtrip → `updateAllFields()` returns `["Figure": 1]` (pre-fix: `[:]`)
- `testFieldParserHandlesNativeWord5RunSEQ` — native-Word emission form (constructed by hand, no roundtrip dependency) detected with correct span boundaries (`startRunIdx`, `endRunIdx`, `cachedResultRunIdx`)
- `testUpdateAllFieldsRewritesNativeWord5RunCachedRunRawXML` — **P1 rawXML-shadowing regression test**: hand-built native-Word 5-run paragraph with `cachedRun.rawXML = "<w:t xml:space=\"preserve\">999</w:t>"`. Pre-P1-fix: `Run.toXML()` emits stale `999` despite `Run.text == "1"`. Post-P1-fix: rawXML spliced to `>1<`, emitted XML reflects new value, `xml:space="preserve"` preserved.

Suite: 809 → 813 (+4, 0 failures, 1 pre-existing skip).

#### Scope

Body paragraphs only (this fix). Header / footer / footnote / endnote container coverage tracked separately as [#25](https://github.com/PsychQuant/ooxml-swift/issues/25). FieldParser inline SDT / hyperlink / fieldSimple / alternateContent paragraph-surface coverage tracked as [#26](https://github.com/PsychQuant/ooxml-swift/issues/26).

#### Affected MCP tools (transitive via che-word-mcp dep bump)

- `update_all_fields` → now finds and updates SEQ fields in canonical 5-run form (after disk roundtrip / native Word emission). Previously only worked on in-memory `wrapCaptionSequenceFields` output before save.
- `list_captions` → benefits transitively via shared FieldParser.

### v0.22 milestone — planned removals

- `Paragraph.commentIds` stored field (deprecated v0.21.4): consumers SHALL migrate to `commentRangeMarkers` (writes) or `commentRangeIds` computed (reads) before v0.22.
- `WordDocument.insertEquation(at: Int?, latex:, displayMode:)` legacy overload (deprecated v0.21.5): consumers SHALL migrate to `insertEquation(at: InsertLocation, latex:, displayMode:)` before v0.22.
- `Hyperlink.text` setter (deprecated v0.21.6): consumers SHALL migrate to `hyperlink.runs = [Run(text: "x")]` direct assignment before v0.22.

## [0.21.9] - 2026-04-30

### Fixed — `updateAllFields` now traverses `.table` and `.contentControl` containers ([PsychQuant/che-word-mcp#268](https://github.com/PsychQuant/che-word-mcp/issues/268))

`WordDocument.updateAllFields` body loop only processed top-level `.paragraph` BodyChild cases — silently skipped `.table` and `.contentControl(_, children:)`. SEQ fields anchored inside table cells or block-level SDTs were never updated, surfacing as stale cachedResults / "no SEQ fields found" for callers.

This is the same gap that #220 (v0.20.6) closed for `findBodyChildContainingText` — `updateAllFields` was added in v0.10.0 and never got the matching recursive-traversal upgrade. Document docs commonly have caption paragraphs inside table cells (figure/table captions sit inside the table they describe), surfacing the bug whenever `update_all_fields` runs.

#### Fix

New `walkAndProcessBodyChildForFields` recursive walker mirrors the recursion pattern from `findBodyChildContainingText`:

- `.paragraph` → `processParagraph` (same as before)
- `.table` → walks all rows × cells × paragraphs + nested tables
- `.contentControl(_, children:)` → recurses into block-level SDT children
- `.bookmarkMarker` / `.rawBlockElement` → skip

#### Heading-count semantics decision

Only **top-level direct `.paragraph`** body children count toward `currentHeadingCount` (chapter-reset). Headings nested inside tables / SDTs do NOT increment. Rationale: document workflows put chapter headings at body top level; SDT/table-internal headings would create false resets. Pinned by `testUpdateAllFieldsHeadingResetIgnoresContainerNestedHeadings`.

#### Test coverage

`Issue94UpdateAllFieldsContainerCoverageTests` (4 sub-tests):
- `testUpdateAllFieldsRecursesIntoTableCellParagraphs` — primary reproducer: SEQ in table cell (RED pre-fix)
- `testUpdateAllFieldsRecursesIntoSDTChildParagraphs` — SEQ in block-level SDT (RED pre-fix)
- `testUpdateAllFieldsTopLevelUnaffectedByTableContents` — counter walks document order interleaving top-level + cell paragraphs (RED pre-fix)
- `testUpdateAllFieldsHeadingResetIgnoresContainerNestedHeadings` — heading-count semantics: container-nested heading doesn't trigger SEQ reset

Suite: 805 → 809 (+4, 0 failures, 1 pre-existing skip).

#### Known limitations (follow-ups tracked separately)

- **Coverage limited to body**: header / footer / footnote / endnote SEQ scans still walk flat `.paragraphs` view (`WordDocument+UpdateAllFields.swift:88-156`, see `Header.swift:71-94`). SEQ fields anchored in header/footer table cells, footer SDT children, footnote tables, or endnote containers are still silently skipped. The body-side scenario (the most common document layout) is fixed; the parallel container families are tracked as a separate child issue.
- **Inline SDT / hyperlink / fieldSimple paragraph surfaces**: `FieldParser.parse(paragraph:)` only walks `para.runs[*].rawXML`. SEQ inside inline SDT (`para.contentControls`), hyperlink runs (`para.hyperlinks[*].runs[*].rawXML`), `<w:fldSimple>` wrappers (`para.fieldSimples`), or `<mc:AlternateContent>` fallbacks are still missed. Same pattern as the OMML wrapper-paths fix in #92, tracked separately.

#### Affected MCP tools (transitive via che-word-mcp dep bump)

- `update_all_fields` → now finds and updates SEQ fields inside body-level table cells / SDT children (no MCP source change needed; header/footer/footnote/endnote and inline SDT surfaces still pending follow-ups)

### Fixed — `wrapCaptionSequenceFields` SEQ run inherits `position` from source run ([PsychQuant/che-word-mcp#267](https://github.com/PsychQuant/che-word-mcp/issues/267))

When the splice logic in `WordDocument.wrapCaptionSequenceFields` ran on a paragraph whose runs were source-loaded with explicit `position > 0`, the new SEQ field run was constructed with default `position = nil`. Paragraph emit (`Paragraph.swift:560-740`) bifurcates by position field:

- **Positioned section** (`position > 0`): sorted by position, stable insertion order
- **Legacy post-content section** (`position == nil` / `0`): emitted AT THE END

So `[preText@1, postText@1]` (both inheriting source position) emit in the positioned section in array order, while `seqRun@nil` lands in the legacy section. Result: SEQ field appended at end of paragraph instead of spliced at match position. User-visible: caption like `「圖 4-1：xxx」` rendered as `「圖 4-：xxx1」`.

Pre-existing `WrapCaptionSequenceFieldsTests` didn't catch this because the test pattern `Paragraph(text: "...")` constructs runs with `position = nil`, so all three new runs share the legacy emit path with no bug visible. Real Word documents have positioned source runs, surfacing the bug only on real docx data.

#### Fix

One-line change in `Sources/OOXMLSwift/Models/WordDocument+WrapCaptionSequenceFields.swift:288`:

```swift
seqRun.position = preRun.position
```

SEQ run now inherits the source run's position, so all three (preText, seqRun, postText) emit in the same section at the same position. Stable sort preserves insertion order: preText → seqRun → postText.

#### Test coverage

`Issue93WrapCaptionSeqPlacementTests` (5 sub-tests):
- `testSingleRunCaptionPlacesSEQInPlaceOfDigit` — baseline positional sanity
- `testMultiRunCaptionPlacesSEQAtMatchPosition` — multi-run pre-state
- `testCaptionWithDigitInsideMixedRunPreservesSurroundingText` — splice integrity check
- `testSingleRunCaptionRoundTripPreservesSEQPosition` — write/read roundtrip
- `testWrapWithExplicitRunPositionPreservesSplicePosition` — **primary reproducer**: source-loaded `position = 1` mimics real Word doc; pre-fix RED, post-fix GREEN

Suite: 800 → 805 (+5, 0 failures, 1 pre-existing skip).

### Fixed — `Comment.paragraphIndex` linker now uses flat-paragraph counter ([PsychQuant/che-word-mcp#265](https://github.com/PsychQuant/che-word-mcp/issues/265)) — **observable behavior change**

`DocxReader`'s comment-link pass at `Sources/OOXMLSwift/IO/DocxReader.swift:440-447` previously wrote `Comment.paragraphIndex = body.children.enumerated() index`, which counts `.table` / `.contentControl` / `.bookmarkMarker` / `.rawBlockElement` alongside `.paragraph`. Callers using the documented `getParagraphs()[paragraphIndex]` pattern got the wrong paragraph (off-by-N where N = number of non-paragraph siblings before the commented paragraph). The off-by-one originally reported in #87 was a coincidence of the user's docx layout (1 table before the commented paragraph); a docx with N tables/SDTs would show off-by-N.

#### Fix

Replaced the body.children loop with a flat-paragraph counter walker that mirrors `getParagraphs()` semantics — recurses into `.contentControl` children, skips `.table` / `.bookmarkMarker` / `.rawBlockElement`. Same convention-split pattern as `propagateRevisionsFromBodyChildren` (revisions linker, since v0.19.5+ #56 R5-CONT-2 P0 #1+#5).

```swift
var commentFlatParaCounter = 0
func linkCommentMarkers(in para: Paragraph) {
    for commentId in para.commentRangeIds {
        if let idx = document.comments.comments.firstIndex(where: { $0.id == commentId }) {
            document.comments.comments[idx].paragraphIndex = commentFlatParaCounter
        }
    }
    commentFlatParaCounter += 1
}
func walkBodyChildForCommentLinker(_ child: BodyChild) {
    switch child {
    case .paragraph(let para): linkCommentMarkers(in: para)
    case .contentControl(_, let inner): for c in inner { walkBodyChildForCommentLinker(c) }
    case .table, .bookmarkMarker, .rawBlockElement: return
    }
}
for child in document.body.children { walkBodyChildForCommentLinker(child) }
```

#### Behavior change — read CAREFULLY

This is a **bug fix** but also a **caller-visible behavior change**:

- Callers using the documented `getParagraphs()[comment.paragraphIndex]` pattern: **now correct** for all body layouts. Previously off-by-N for any layout with non-paragraph body children before the commented paragraph.
- Callers manually compensating with `paragraphIndex - 1` (or `- N`) to work around the bug: **will over-correct** and need to remove their compensation. Audit downstream code that does any arithmetic on `Comment.paragraphIndex`.
- Callers consuming `Comment.paragraphIndex` directly (without indexing into `getParagraphs()`): **now matches** the flat-paragraph index. Previously matched body.children enum index. The two semantics diverge whenever the body has tables / SDTs.

#### New behavior — SDT recursion

Pre-fix the linker did NOT recurse into `.contentControl` children, so comments anchored to paragraphs inside block-level SDTs had `paragraphIndex` left at the model's default (`-1` if never written, or whatever the application set). Post-fix the linker recurses into SDTs matching `getParagraphs()` recursion. Comments inside SDTs now get a valid `paragraphIndex`.

#### Out of scope (unchanged)

- Comments anchored to paragraphs inside table cells: linker still does not enter table cells. `paragraphIndex` for cell-anchored comments remains unset by the body-level walker. This matches `getParagraphs()` semantics (which also excludes table cells; use `getAllParagraphs()` for full traversal). Cell-comment linkage is an additive enhancement (separate issue if real-world impact observed).

#### Test coverage

`Issue87CommentParagraphIndexTests` (4 sub-tests):
- `testCommentParagraphIndexMatchesGetParagraphsWith0Tables` — baseline regression: no body-children non-paragraph siblings, `paragraphIndex == 1` (no behavior change for plain layouts)
- `testCommentParagraphIndexMatchesGetParagraphsWith1TableBefore` — primary fix: `body.children = [P, table, P(comment)]` → `paragraphIndex == 1` (was 2 pre-fix)
- `testCommentParagraphIndexMatchesGetParagraphsWithSDTContaining` — SDT recursion: `body.children = [P, sdt(P(comment)), P]` → `paragraphIndex == 1` (was -1 pre-fix; never linked)
- `testCommentParagraphIndexUnaffectedWhenCommentInsideTableCell` — out-of-scope guard: cell-anchored comments stay unlinked at body-level walker (current behavior, intentional)

Suite: 796 → 800 (+4, 0 failures, 1 pre-existing skip).

#### Affected MCP tools (transitive via che-word-mcp dep bump)

- `list_comments` → returns correct `paragraph_index` matching `get_paragraphs[idx]`
- `get_comment_thread` → reads via `Comments.comments[idx].paragraphIndex`, fixed transitively
- `list_comment_threads` → same path

No MCP source changes needed; behavior change surfaces via `che-word-mcp` v3.17.5 dep bump.

## [0.21.8] - 2026-04-29

Two lib-only post-#85 verify follow-ups, paired into a single dep bump for `che-word-mcp` consumers.

### Fixed — `insertEquation` inline-mode error semantics (closes [PsychQuant/che-word-mcp#91](https://github.com/PsychQuant/che-word-mcp/issues/91))

`WordDocument.insertEquation(at: InsertLocation, latex:, displayMode:)` previously silently no-op'd when called with `inlineMath` mode and a non-`paragraphIndex` anchor type (e.g., `.atEnd`, `.bookmark`, `.contentControlByTag`), and accepted out-of-bounds `paragraphIndex` values without complaint. Both classes now surface dedicated `InsertLocationError` cases:

- `InsertLocationError.inlineModeRequiresParagraphIndex` — thrown when inline mode is requested with any anchor type other than `.paragraphIndex`. Inline math by definition lives inside an existing paragraph; other anchor types implicitly create a new paragraph, which contradicts the inline contract.
- `InsertLocationError.invalidParagraphIndex(Int)` — thrown when `paragraphIndex` is negative or `≥ topLevelParagraphCount`. The bounds check counts only top-level `<w:p>` children of `body.children` (matches the lib's #221/#75/#79 family convention; SDT-nested paragraphs are not counted).

#### Why the bounds-check uses top-level paragraph count

A literal `getParagraphs().count` recurses into SDTs and would falsely accept indices that point into nested-only paragraphs — but those paragraphs aren't addressable via `paragraphIndex` (which targets `body.children`). The corrective fix narrowed the comparison to `body.children.reduce(0) { count, child in case .paragraph = child ? count + 1 : count }`. See `Sources/OOXMLSwift/Models/Document.swift:3978-4001`.

#### Test coverage

`Issue91InlineModeRejectionTests` (11 sub-tests):
- 3 anchor-type rejection cases (`.atEnd`, `.bookmark`, `.contentControlByTag`) → `inlineModeRequiresParagraphIndex`
- 4 bounds-check cases (`-1`, `paragraphCount`, `paragraphCount + 5`, `Int.max`) → `invalidParagraphIndex`
- 4 corrective cases: SDT-nested-only doc + mixed top-level+SDT + empty doc + boundary at `topLevelParagraphCount`

Suite: 791 → 793 (+2 net after F1 corrective consolidation).

### Fixed — `flattenedDisplayText` OMML coverage extended to wrapper paths (closes [PsychQuant/che-word-mcp#92](https://github.com/PsychQuant/che-word-mcp/issues/92))

`Paragraph.flattenedDisplayText()` walked OMML in the top-level `runs` loop only after #85's v0.21.5 fix. The 3 sibling surface paths — `hyperlinks[].runs`, `fieldSimples[].runs`, `alternateContents[].fallbackRuns` — still used `runs.map { $0.text }.joined()` and silently dropped any `<m:oMath>` inside those wrappers. Anchor lookups against paragraphs containing inline math inside wrapper-nested runs failed the same way #85's primary bug failed (silent 0-match).

#### Solution

Extracted the OMML walk into a `private static func flattenRunsWithOMML(_ runs: [Run]) -> String` helper at `Sources/OOXMLSwift/Models/InsertLocation.swift:310-320`. Routed all 4 wrapper paths through the helper:

```swift
public func flattenedDisplayText() -> String {
    var parts: [String] = []
    parts.append(Self.flattenRunsWithOMML(runs))
    for h in hyperlinks { parts.append(Self.flattenRunsWithOMML(h.runs)) }
    for f in fieldSimples { parts.append(Self.flattenRunsWithOMML(f.runs)) }
    for ac in alternateContents { parts.append(Self.flattenRunsWithOMML(ac.fallbackRuns)) }
    for cc in contentControls { parts.append(flattenContentControlText(cc)) }
    return parts.joined()
}
```

The `contentControls` path remains on its existing `flattenContentControlText` helper (different recursion strategy via `TextReplacementEngine.flatTextOfContentXML`, established in #215). The cheap `raw.contains("oMath")` short-circuit gates `OMMLParser` invocation per run — benign docs pay only an `Optional` unwrap + substring scan.

#### Test coverage

`Issue92OMMLWalkSurfaceCoverageTests` (5 sub-tests):
- `testHyperlinkRunsWithInlineMathFlattenIncludeMathText` (α inside `<w:hyperlink>`)
- `testFieldSimpleRunsWithInlineMathFlattenIncludeMathText` (β inside `<w:fldSimple>`)
- `testAlternateContentFallbackRunsWithInlineMathFlattenIncludeMathText` (γ inside `<mc:Fallback>`)
- `testTopLevelRunsRegressionAfterRefactor` — pins #85 contract under helper-based impl
- `testPlainHyperlinkFlattensWithoutOMML` — non-OMML helper guard

Suite: 793 → 796 (+3 from #92 over the #91-only baseline; +5 over v0.21.7's 791).

### Behavior change

Strict superset of pre-fix lookup behavior. Anchors that previously found text continue to find it; anchors against wrapper-nested OMML paragraphs now succeed where they previously silently 0-matched. No API change (helper is `private static`).

### Follow-ups filed (not in scope)

Devils-advocate verify of #92 surfaced 4 structurally-identical sibling bugs at neighboring container levels (DA-1..DA-4 = direct-child OMML in `<w:p>` / `<w:hyperlink>` / `<mc:Fallback>` + nested wrapper). Filed as `che-word-mcp` #99-#103 for separate disposition. None are regressions introduced by v0.21.8.

### Test status

- 796 tests, 1 skipped, 0 failures
- TDD verified for both fixes (RED on baseline, GREEN post-fix)

## [0.21.7] - 2026-04-29

### Added — public anchor-lookup API (closes [PsychQuant/che-word-mcp#86](https://github.com/PsychQuant/che-word-mcp/issues/86))

Three previously-internal helpers on `WordDocument` are now `public`, eliminating the fork-and-diverge pattern external Swift SPM consumers (rescue scripts, dxedit CLI, third-party tooling) had to follow:

- `public func findBodyChildContainingText(_ needle: String, nthInstance: Int = 1) -> Int?` — instance method on `WordDocument`. Returns the index in `body.children` of the n-th BodyChild whose flattened text contains `needle`, or `nil` if no match. `nthInstance < 1` or empty `needle` returns `nil` (defensive contract).
- `public static func bodyChildContainsText(_ child: BodyChild, needle: String) -> Bool` — primitive for callers building custom traversal. Recurses into `.contentControl(_, children:)` and walks `.table` cells (per #220); returns `false` for `.bookmarkMarker` and `.rawBlockElement` (no flattened text).
- `public static func tableContainsText(_ table: Table, needle: String) -> Bool` — depth-bounded table walker covering `rows[].cells[].paragraphs[]` + `cells[].nestedTables[]`. Returns true on first match (short-circuit).

#### Why minimal exposure (Option C from triage)

The issue's suggested API surface included an `AnchorLookupOptions` struct with toggles for `traverseContentControls` / `traverseTableCells` / `traverseBlockSDT`. We deliberately deferred that:

- The internal helper already traverses all surfaces by default (post-#68); exposing it 1:1 means external consumers get *exactly* what `che-word-mcp`'s MCP tools see — zero divergence.
- `AnchorLookupOptions` is feature creep until an actual consumer asks for narrowing. Easier to add options later than to remove them (semver: adding a default-arg overload is non-breaking; changing defaults is).
- Smaller test surface (10 tests vs ~16 for the option-rich version).

If a future consumer needs opt-out for `.table` or `.contentControl` traversal, file a follow-up; the public primitives `bodyChildContainsText` + `tableContainsText` are already exposed for callers building custom traversal.

#### Test coverage

`Issue86PublicAnchorLookupTests` (10 sub-tests):
- Top-level paragraph match + nthInstance disambiguation (3)
- Empty needle / negative instance defensive contract (1)
- ContentControl child traversal (1)
- Table cell traversal (1)
- Bookmark / rawBlockElement skip (1)
- Static `bodyChildContainsText` primitive (2)
- Static `tableContainsText` walking nested tables (1)
- Round-trip parity test: public lookup result matches `.afterText` resolution (1)

Suite total: 770 → 780 (0 failures, 1 skip).

#### Backward compatibility

Pure additive — no breaking changes. Existing internal `WordDocument` callers continue to use the same code path; the `private` → `public` keyword change has no caller-side impact.

## [0.21.6] - 2026-04-29

### Changed — API mutation surface safety bundle (Refs PsychQuant/ooxml-swift#5)

Closes the 3 sub-findings (F5/F6/F13) from che-word-mcp#56 verification via the `mutation-surface-fix` SDD bundle.

#### F5 — `Hyperlink.text` setter deprecation

The setter at `Hyperlink.swift:61-64` is now `@available(*, deprecated, message: "Mutates runs destructively (loses formatting / rawElements). Use .runs directly to preserve formatting; assign a single Run to replace, append/insert Runs to extend.")`. Runtime behaviour preserved (still collapses runs to a single Run carrying the new text). Compile-time warning fires at every set-site, producing a punch-list for v0.22 removal. Getter is unchanged.

#### F6 — Position type cascade (`Int = 0` → `Int? = nil`)

13 typed-child position fields converted from non-optional `Int` (default 0) to optional `Int?` (default `nil`):

- `Hyperlink.position` / `Run.position` / `AlternateContent.position` / `FieldSimple.position` / `StructuredDocumentTag.position`
- 8 `ParagraphChildMarkers` types: `BookmarkRangeMarker` / `CommentRangeMarker` / `PermissionRangeMarker` / `ProofErrorMarker` / `SmartTag` / `CustomXmlBlock` / `BidiOverride` / `UnrecognizedChildElement`

Initializers default to `nil`. Reader-loaded children carry explicit positive positions (1-based, populated by `DocxReader.parseParagraph`). API-built children default to `nil` → emit at append-mode position (after the highest explicit position in the same collection). `Paragraph.toXMLSortedByPosition()` partition logic uses `(position ?? 0) > 0` (sort path) and `(position ?? 0) == 0` (legacy post-content append path) — preserves v0.21.5 behaviour for both Reader-loaded and API-built children.

**Migration**: callers that read `position` as `Int` need `position ?? 0` (or any explicit fallback). Test/internal sites updated; external consumers will get a compile error pointing at the optional unwrap requirement.

#### F13 — `Run.toXML()` `xml:space="preserve"` autosense

`Run.toXML()` now emits `xml:space="preserve"` only when text contains semantically significant whitespace:

- text begins with whitespace (`" leading"` → flag)
- text ends with whitespace (`"trailing "` → flag)
- text contains 2+ consecutive whitespace chars (`"two  spaces"` → flag)
- single internal whitespace (`"hello world"` → no flag, XML normalises)
- empty text (`""` → no flag)
- consecutive tabs (`"a\t\tb"` → flag); leading newline (`"\nfoo"` → flag)

Pre-fix the attribute was emitted unconditionally — harmless but non-canonical. Post-fix the attribute appears only when needed.

**Side effect**: document-fixture round-trip output is ~3 percentage points smaller than v0.21.5 (matrix-pin in `testDocumentContentEqualityInvariant` relaxed 0.10 → 0.135 to acknowledge the intentional output reduction).

### Migration

| Caller pattern | Action |
| -------------- | ------ |
| `hyperlink.text = "x"` | Compiles with deprecation warning. Migrate to `hyperlink.runs = [Run(text: "x")]` before v0.22 |
| `someChild.position` (read as `Int`) | Use `pos ?? 0` for legacy semantic, or `pos ?? someDefault` |
| `someChild.position > 0` | Replace with `(someChild.position ?? 0) > 0` |
| `Run(text: "Hello").toXML()` | No longer contains `xml:space="preserve"` — use `Run(text: "Hello").toXML().contains("<w:t>Hello</w:t>")` for assertions |

### v0.22 milestone update

`Hyperlink.text` setter now joins:
1. `Hyperlink.text` setter (this release — v0.21.6)
2. `Paragraph.commentIds` field (#6 — v0.21.4)
3. `insertEquation(at: Int?)` overload (#84 — v0.21.5)

### Tests

`Tests/OOXMLSwiftTests/Issue5MutationSurfaceTests.swift` — 13 tests (3 default-position + 3 emit-partition + 7 xml:space autosense). Suite 757 → 770 (1 pre-existing skip, 0 failures).

### SemVer

Patch release. Deprecation is non-breaking. `Int? = nil` cascade is technically source-breaking (callers reading `position` as `Int` now need `?? 0`), but lib is still 0.x; in practice 0 source-tree call sites broke (test sites updated in this commit). External SPM consumers will see the requirement at recompile time.

## [0.21.5] - 2026-04-29

### Added — `insertEquation(at: InsertLocation, ...)` overload (Refs PsychQuant/che-word-mcp#84)

New `WordDocument.insertEquation(at: InsertLocation, latex: String, displayMode: Bool = false) throws` overload. Mirrors `insertImage` / `insertParagraph` signature so external Swift SPM consumers (rescue CLI, planned dxedit CLI per `macdoc#92`) no longer need to reimplement text → bodyChild Int conversion.

- **Display mode**: routes through `insertParagraph(_:at:)`; all 6 `InsertLocation` cases supported via delegation
- **Inline mode**: only `.paragraphIndex` accepted (per che-word-mcp#67 F2 inline-mode anchor rejection); other cases throw `InsertLocationError.invalidParagraphIndex(-1)` sentinel (cleanup deferred to follow-up — see che-word-mcp#91)
- Legacy `(at: Int?, ...)` overload `@available(*, deprecated)` — v0.22 removal alongside `Hyperlink.text` setter (#5) and `Paragraph.commentIds` field (#6)

### Fixed — `Paragraph.flattenedDisplayText()` OMML coverage (Refs PsychQuant/che-word-mcp#85)

Previously `flattenedDisplayText` walked typed run children (`runs` / `hyperlinks` / `fieldSimples` / `alternateContents` / `contentControls`) but skipped OMML (`<m:oMath>` / `<m:oMathPara>`) subtrees stored on `Run.rawXML`. Result: any `before_text` / `after_text` MCP anchor crossing inline math span silently 0-matched.

- New `MathComponent.visibleText` accessor on protocol + per-type implementation across all 11 concrete types: `MathRun` / `MathFraction` / `MathSubSuperScript` / `MathAccent` / `MathRadical` / `MathNary` / `MathDelimiter` / `MathFunction` / `MathLimit` / `UnknownMath` / `MathMatrix`. `[MathComponent].visibleText` extension joins arrays in order.
- `Paragraph.flattenedDisplayText()` walks runs in order; for each run with `rawXML?.contains("oMath") == true`, parses via `OMMLParser.parse(xml:)` and emits `.visibleText` at the run's source position.

### Fixed — `insertEquation` writes both rawXML fields (verify in-scope fix, batched-verify of #84+#85)

`Document.swift` `insertEquation(at: InsertLocation, ..., displayMode: true)` now sets `run.rawXML = omml` alongside the existing `run.properties.rawXML = omml` write. Without this, the canonical batch-CLI workflow (sequential insert → next anchor lookup) silently mis-resolved anchors because `flattenedDisplayText` reads `run.rawXML` (read-side, populated by `DocxReader.parseRun`) but the write-side sink is `properties.rawXML` (only round-trips through disk re-parse). This was BLOCKING #1 from the 6-AI verify of e53fa00.

### Migration

| Caller pattern | Action |
| -------------- | ------ |
| `insertEquation(at: 5, latex: "x")` (legacy `Int?` overload) | Compiles with deprecation warning. Migrate to `try insertEquation(at: .paragraphIndex(5), latex: "x")` before v0.22 |
| `insertEquation` `before_text` / `after_text` anchors | Now natively supported via new overload — no manual text → Int conversion needed |
| `Paragraph.flattenedDisplayText()` against paragraphs without inline math | Behaviour unchanged (additive-only OMML walk) |
| `Paragraph.flattenedDisplayText()` against paragraphs WITH inline math | Now includes math text in flatten output. **Prior callers depending on math text being silently dropped will see new tokens** — but no legitimate caller should depend on silent text loss |

### Tests

`Tests/OOXMLSwiftTests/Issue84InsertEquationLocationTests.swift` (6 tests: afterText / beforeText / paragraphIndex / inline-mode rejection / textNotFound error / verify-fix regression for fresh-insert flatten visibility)
`Tests/OOXMLSwiftTests/Issue85InlineMathFlattenTests.swift` (8 tests: 4 `MathComponent.visibleText` accessor + inline mid-paragraph + nested fraction + plain regression + array helper)

Suite 743 → 757 (1 pre-existing skip, 0 failures).

### SemVer

Patch release. Throws are additive on already-malformed input (inline-mode rejection); new APIs are additive; the deprecated legacy overload still compiles and works. **Internal protocol requirement** `MathComponent.visibleText` (no default impl) is technically SemVer-breaking for external `MathComponent` conformers; audit confirms zero external conformers in the workspace, so practical impact is nil.

### Verify

6-reviewer ensemble (5 Claude teammates + Codex CLI gpt-5.5 xhigh) — verify report at PsychQuant/che-word-mcp#84 [issuecomment-4340218249](https://github.com/PsychQuant/che-word-mcp/issues/84#issuecomment-4340218249). 2 BLOCKING refutations from Devil's Advocate; #1 fixed in-scope (commit `f1f7a41`), #2 deferred as follow-up (PsychQuant/che-word-mcp#90 — H₀ Unicode subscript anchor matching).

### Follow-ups filed (Step 5b triage)

- PsychQuant/che-word-mcp#90 — P3 enhancement: H₀ Unicode subscript anchors don't match flatten output
- PsychQuant/che-word-mcp#91 — P2 bug: insertEquation inline-mode silent no-op + misleading invalidParagraphIndex(-1) sentinel
- PsychQuant/che-word-mcp#92 — P3 enhancement: extend flattenedDisplayText OMML walk to hyperlinks/fieldSimples/AC paths

## [0.21.4] - 2026-04-29

### Changed — Roundtrip loud-fail bundle (Refs PsychQuant/ooxml-swift#6)

Closes the 2 sub-findings (F8/F9) surfaced during PsychQuant/che-word-mcp#56 verification. Both tighten the typed-edit / raw-XML drift surface that previously produced silent corruption.

#### F8 — AlternateContent.fallbackRuns dirty-tracking + emit-time throw

`AlternateContent.fallbackRuns` is now backed by a `didSet` observer that flips a new `public private(set) var fallbackRunsModified: Bool` to `true` on any mutation (assignment, indexed write, append, etc.). Construction-time assignment via `init(rawXML:fallbackRuns:position:)` does NOT fire `didSet`, so Reader-loaded values start clean — this is the load-bearing invariant.

A new `Paragraph.toXMLThrowing() throws -> String` performs the dirty-check before delegating to the existing non-throwing `toXML()`. When any `AlternateContent` in `alternateContents` has `fallbackRunsModified == true`, the throwing emit returns `RoundtripError.unserializedFallbackEdit(position: ac.position)` instead of silently emitting stale `rawXML`.

`DocxWriter.xmlForBodyChild` and the four container emit paths (`Header.toXML`, `Footer.toXML`, `Footnote.toXML`, `Endnote.toXML`, plus the two `*Collection.toXML` aggregates) cascade the new `throws` so the throw surfaces at the actual save boundary. The non-throwing `Paragraph.toXML()` is preserved unchanged for in-memory inspection / debug callers, bounding the SemVer impact (deviation from design D2 documented in `openspec/changes/roundtrip-loud-fail/tasks.md` Group 3).

#### F9 — commentIds deprecation + computed `commentRangeIds`

`Paragraph.commentIds` is now `@available(*, deprecated, message: "Use commentRangeMarkers (source of truth since Phase 4) or the computed commentRangeIds. Stored commentIds is no longer populated by Reader since v0.21.4 and will be removed in v0.22.")`. The stored field is retained for one minor (callers that mutate it via `Document.insertComment` etc. continue to compile) but Reader no longer populates it on load.

A new `public var commentRangeIds: [Int]` computed property derives the canonical list from `commentRangeMarkers`, returning unique ids in order of first appearance and reflecting both Reader-loaded and post-load marker mutations. The Reader-side comment→paragraph linkage (`paragraphIndex` assignment) was switched to read from `commentRangeIds` so the existing comment-paragraph mapping behaviour is preserved.

(Deviation from design D3: planned full conversion to computed property would have broken `Document.insertComment` / `deleteComment` and 5+ test suites; pragmatic substitute documented in `openspec/changes/roundtrip-loud-fail/tasks.md` Group 4. v0.22 milestone removal is unaffected.)

#### New error type

`RoundtripError: Error, LocalizedError, Equatable` (in `Sources/OOXMLSwift/Errors/RoundtripError.swift`) carries the `unserializedFallbackEdit(position:)` case. Per-domain error enum mirrors `XMLHardeningError` (#7) and the existing pattern. Apply-time deviation from spec: spec assumed an existing `OOXMLError` enum; the change creates a new per-domain enum to match the established codebase pattern.

#### Migration

| Caller pattern | Action |
| -------------- | ------ |
| `paragraph.toXML()` (in-memory, no save) | None — non-throwing emit unchanged |
| `DocxWriter.write(...)` against valid input | None — no-op round-trips byte-equivalent to v0.21.3 |
| `DocxWriter.write(...)` after typed `fallbackRuns` edit without rawXML regen | Now throws `RoundtripError.unserializedFallbackEdit(position:)` instead of silently writing stale XML — caller catches + surfaces |
| `paragraph.commentIds` (read) | Deprecation warning fires; migrate to `paragraph.commentRangeIds` |
| `paragraph.commentIds = [...]` (write) | Compiles with deprecation warning; v0.22 removes the field |
| `header.toXML()` / `footer.toXML()` / `footnote.toXML()` / `endnote.toXML()` | Now `throws` — add `try` |
| `xmlForBodyChild(...)` | Now `throws` — add `try` |

#### Tests

`Tests/OOXMLSwiftTests/Issue6RoundtripLoudFailTests.swift` — 10 new tests covering all spec scenarios (didSet flag for 4 mutation patterns; emit throws on dirty / clean / multi-AC; commentRangeIds reader/live; comment marker round-trip preservation). Suite 733 → 743 (1 pre-existing skip, 0 failures).

#### SemVer

Patch release (v0.21.4). Throws are additive on already-mutated typed-edit input; no observable behaviour change for valid `.docx` corpus that doesn't touch `fallbackRuns`. Caller compile signatures change for `xmlForBodyChild` / `Header.toXML` / `Footer.toXML` / `Footnote.toXML` / `Endnote.toXML` / `*Collection.toXML` (all gained `throws`). The non-throwing `Paragraph.toXML()` is preserved for in-memory use.

## [0.21.3] - 2026-04-29

### Security — XML input hardening bundle (Refs PsychQuant/ooxml-swift#7)

Closes the 4 sub-findings (F10/F11/F12/F14) surfaced during PsychQuant/che-word-mcp#56 verification. All four close attack-surface gaps at the `DocxReader` / `DocxWriter` raw-bytes / root-attribute boundary. **No public API change for valid input** — every change is additive on already-malformed or potentially malicious input.

#### F10 — DTD pre-scan reject

`DocxReader.read(from:)` now pre-scans every container part's raw bytes for `<!DOCTYPE` (case-insensitive ASCII variants) before constructing `XMLDocument(data:)`. Throws `XMLHardeningError.dtdNotAllowed(part:)` on hit. Closes the billion-laughs / quadratic-blowup attack surface — Foundation's `XMLDocument` disables external entities by default but does NOT cap internal entity expansion.

Applied at all 11 `XMLDocument(data:)` call sites: `word/document.xml`, `word/styles.xml`, `word/numbering.xml`, `word/header*.xml`, `word/footer*.xml`, `word/footnotes.xml`, `word/endnotes.xml`, `docProps/core.xml`, `word/comments.xml`, `word/commentsExtended.xml`, `word/_rels/document.xml.rels`. (Spec/design estimated 12; actual count is 11.)

#### F11 — XMLParser SAX root-attr parser

`parseContainerRootAttributes(from:)` is now backed by `Foundation.XMLParser` in SAX mode. Captures the first start-element's `attributes` dictionary then `abortParsing()`. Handles arbitrary namespace prefix variants natively — previously the string-prefix matcher hardcoded each container's open-tag literal (`<w:document` / `<w:hdr` / etc.) and silently returned `[:]` for legitimate variants like `<wordml:document>` or default-namespace `<document xmlns="...">`.

The `rootElementOpenPrefix:` parameter is **removed** from the public signature — caller migration is mechanical (drop the second argument).

#### F12 — Attribute-name whitelist on ingest + emit

Both `DocxReader.splitAttributes` and `DocxWriter.renderDocumentRootOpenTag` now validate every root-level attribute name against the XML 1.0 NameChar regex `^[A-Za-z_:][A-Za-z0-9._:-]*$`. Throws `XMLHardeningError.invalidAttributeName(name:context:)` on violation (`context` = `"split-attributes"` for reader, `"document root"` for writer). Closes the corruption-transit path where malformed names from a corrupted source could ride through reader → writer and produce invalid XML in saved output.

#### F14 — 64 KiB attribute-value byte cap

`DocxReader.splitAttributes` enforces a 64 KiB UTF-8 byte cap per root-level attribute value. Throws `XMLHardeningError.attributeValueTooLarge(name:byteSize:cap:)` when exceeded. Cap rationale: ~1000× the largest legitimate `mc:Ignorable` (~200 chars) / `xmlns:*` (~150 chars) value observed in real OOXML corpora. Truncation is unsafe (would break namespace declarations), so the helper throws.

#### New error type

`XMLHardeningError: Error, LocalizedError, Equatable` (in `Sources/OOXMLSwift/Errors/XMLHardeningError.swift`) carries the three new cases. Per-domain error enum mirrors the existing pattern (`WordError` / `RevisionError` / `ImageError` / etc.). Apply-time deviation from spec: spec assumed an existing `OOXMLError` enum (no global enum exists in this codebase); the change creates a new per-domain enum to match the established pattern.

#### Migration

| Caller pattern | Action |
| -------------- | ------ |
| `DocxReader.read(from:)` against valid `.docx` | None — behaviour unchanged |
| `DocxReader.read(from:)` against attacker / corrupted `.docx` | Now throws `XMLHardeningError.*` instead of silently transiting / DoS amplification |
| `DocxReader.parseContainerRootAttributes(from:rootElementOpenPrefix:)` | Drop second argument: `parseContainerRootAttributes(from:)` |
| `DocxReader.parseDocumentRootAttributes(from:)` | Now `throws` — add `try` |
| `DocxWriter.renderDocumentRootOpenTag(_:)` | Now `throws` — add `try` |
| `DocxReader.splitAttributes(_:)` | Now `throws` + visibility raised to `internal` (was `private`) for `@testable` access — add `try` |

#### Tests

`Tests/OOXMLSwiftTests/Issue7XMLHardeningTests.swift` — 11 new tests covering all spec scenarios (DTD reject in document/header/lowercase variants; SAX root-attr custom-prefix / default-ns / malformed; attr-name validation on reader + writer; cap boundary at 65 535 / 65 536 / 65 537 bytes). Suite 722 → 733 (1 pre-existing skip, 0 failures).

#### SemVer

Patch release (v0.21.3). Throws are additive on already-malformed input; no observable behaviour change for valid `.docx` corpus. Caller compile signatures change for `splitAttributes` / `parseContainerRootAttributes` / `renderDocumentRootOpenTag` / `parseDocumentRootAttributes` (all gained `throws` and/or simplified signature) — these are `internal` / package-internal methods, so external SemVer is unaffected.

## [0.21.0] - 2026-04-28

### Added — wrapCaptionSequenceFields lib API (Refs PsychQuant/che-word-mcp#62)

New public method on `WordDocument` that bulk-converts plain-text caption number portions into SEQ-field-bearing runs. Unblocks `insert_table_of_figures` / `insert_table_of_tables` on documents pasted from external sources (LaTeX-converted Word, Google Docs, Pandoc) where caption numbering is plain text instead of real Word SEQ fields.

#### Public surface

```swift
extension WordDocument {
    public mutating func wrapCaptionSequenceFields(
        pattern: NSRegularExpression,
        sequenceName: String,
        format: SequenceField.SequenceFormat = .arabic,
        scope: TextScope = .body,
        insertBookmark: Bool = false,
        bookmarkTemplate: String? = nil
    ) throws -> WrapCaptionResult
}
```

New supporting types:

- `enum TextScope: Equatable, Sendable { case body, all }` — shared scope vocabulary mirroring `updateAllFields(isolatePerContainer:)` semantics.
- `struct WrapCaptionResult` — per-paragraph structured result with `matchedParagraphs`, `fieldsInserted`, `paragraphsModified: [Int]` (top-level body-child indices), and `skipped: [SkippedParagraph]`.
- `struct SkippedParagraph` — `paragraphIndex` + `reason` + optional `container` (reserved for `.all` scope).
- `enum WrapCaptionError: Error, Equatable` — `patternMissingCaptureGroup(actual:)`, `bookmarkTemplateMissing`, `scopeNotImplemented(TextScope)`.

#### Phase 1 scope: `.body` only

`scope: .all` (cross-container — headers/footers/footnotes/endnotes) throws `WrapCaptionError.scopeNotImplemented(.all)` and lands in v0.21.1 alongside the MCP wrapper integration test. Phase 1's body-only walk recurses into `.table` (rows × cells × paragraphs + nestedTables) and block-level `.contentControl` children, mirroring `Document.replaceInParagraphSurfaces` surface coverage.

#### Idempotency contract

Re-running `wrapCaptionSequenceFields` on an already-wrapped paragraph reports the paragraph in `WrapCaptionResult.skipped` with `reason: "already wraps SEQ <name>"` and **never** double-wraps. Detection covers both:

- Typed `FieldSimple` SEQ emissions (where `instr` contains `"SEQ <name>"`)
- `Run.rawXML`-embedded 5-run `<w:fldChar>` blocks (the emission style `insertCaption` and this method use)

The match-counting walker uses a "rendered" view of the paragraph that inlines existing SEQ `cachedResult` values (extracted from `<w:t>N</w:t>` inside the fldChar block), so the regex can still recognize captions like "Figure 1." after the digit has been moved into a SEQ field's cached result.

#### Bookmark wrap (opt-in)

Default off — passing 23 plain captions through with `insertBookmark: false` adds zero bookmarks (avoids polluting `list_bookmarks`). When `insertBookmark: true`, callers MUST also pass `bookmarkTemplate` containing the literal `${number}` placeholder; the method substitutes the captured numeric and emits `<w:bookmarkStart w:name="<substituted>" w:id="<unique-id>">` / `<w:bookmarkEnd w:id="<same-id>">` immediately around the SEQ run. Unique bookmark IDs come from the existing `WordDocument.nextBookmarkId` counter.

#### Capture group contract

The pattern MUST contain exactly one capture group whose match becomes the SEQ field's `cachedResult` (preserving the user-typed numeral so Word's first-open render shows the original numbering before F9). Patterns with 0 or ≥2 capture groups throw `WrapCaptionError.patternMissingCaptureGroup(actual:)` BEFORE any body mutation.

#### Reported indices

`paragraphsModified` and `SkippedParagraph.paragraphIndex` carry **top-level `body.children` indices**. When a matched paragraph is nested inside a `.table` cell or block-level `.contentControl`, the reported index points to the containing top-level BodyChild — same semantic as `findBodyChildContainingText` (#220). One body child can appear multiple times in `paragraphsModified` if multiple nested paragraphs inside it matched.

#### Tests

`Tests/OOXMLSwiftTests/WrapCaptionSequenceFieldsTests.swift` — 10 sub-tests covering body-scope wrap, idempotent re-run (rendered-text matcher), zero/two capture group rejection, bookmark wrap with template substitution, idempotency over both fldSimple and rawXML emissions, cachedResult preservation for first-open render, table-cell anchor wrap, and `.all` scope deferral. All tests green; full suite 706/706 pass.

Phase 2 (the `wrap_caption_seq` MCP tool in `che-word-mcp`) lands in v3.17.0 once this lib release is available.

## [0.20.6] - 2026-04-28

### Fixed — Text anchor lookup recurses into table cells + block-level SDT (Refs PsychQuant/che-word-mcp#68)

`InsertLocation.findBodyChildContainingText` (used by `.afterText` / `.beforeText` resolution in `insertParagraph`) previously only iterated `.paragraph` BodyChild cases. Anchor text inside a table cell or block-level `<w:sdt>` was silently skipped → `textNotFound` thrown even though the text was present. Real-world document docs (figure / table captions inside table cells) became unanchorable.

#### What changed

- New private static helper `bodyChildContainsText(_:needle:)` walks `.paragraph` (via `flattenedDisplayText()`, post-#63 inline-SDT coverage), `.table` (via `tableContainsText` over `rows[].cells[].paragraphs` + `cell.nestedTables`), and `.contentControl(_, children:)` (recursive on the children list).
- `findBodyChildContainingText` now uses this helper for the per-BodyChild check; counting rule preserved (1 top-level BodyChild containing the needle = 1 `nthInstance` count, regardless of how many nested paragraphs match — same semantic as pre-fix multi-occurrence within ONE paragraph).
- Returned idx is still the TOP-LEVEL `body.children` index, so `.afterText` / `.beforeText` insert at body level adjacent to the entire containing table/SDT, not inside its cells/children. (Use `.intoTableCell` for inside-cell inserts.)
- New empty-needle guard: `findBodyChildContainingText` returns nil for `needle.isEmpty` (pre-fix `String.contains("")` returned true → silent insert at idx 1).

#### Tests

10 new sub-tests in `Issue68TextAnchorTraversalTests`:
- 1-level table cell paragraph
- Nested table (`cell.nestedTables`) paragraph
- Block-level SDT child paragraph
- Nested block SDT (SDT > SDT > paragraph)
- Mixed nesting (SDT > table > cell > paragraph)
- nthInstance ordering across paragraph + table + SDT
- Multi-cell counting pin (1 table with 3 needle cells = 1 instance)
- Empty needle throws `textNotFound`
- Pre-existing inline SDT path (regression pin via `flattenedDisplayText`)
- `textNotFound` still throws for absent needle

Suite: `696 → 706` (+10, 0 fail / 1 skip).

#### Out of scope (verify-68 follow-ups)

- **Parser-side SDT depth limit**: `DocxReader.parseBodyChildren` recurses into `<w:sdt>` children with no explicit depth cap (table nesting is parser-depth-limited to 5 at `Table.swift:80`). Verify-68 DA flagged as P1 pre-existing risk. The new `bodyChildContainsText` adds 2 stack frames per SDT level, amplifying the existing surface but not introducing it. Track separately.
- **Headers / footers / footnotes / endnotes**: those parts have their own `bodyChildren` collections (`Footnote.swift:121`, etc.); the helper only walks `body.children`. Anchor text inside headers/footers/footnote bodies is still unfindable. #220 scope was explicitly body-level traversal; cross-part anchor lookup is a separate enhancement.
- **`.bookmarkMarker` / `.rawBlockElement` (vendor extensions)**: silently return false. Acceptable since vendor extension content is opaque by design.

#### Backward compatibility

Strict superset of pre-fix behavior: anchor lookup now succeeds in MORE cases (table cells + block SDT). No callers should depend on the prior `textNotFound` for those locations. No public API change.

## [0.20.3] - 2026-04-27

### Added — Sub-stack E of paragraph-level content-equality (closes #218)

`Paragraph` now extracts and round-trips `w14:paraId` and `w14:textId` attributes on the `<w:p>` opening tag — Word's revision-tracking GUIDs that anchor paragraph identity for collaborative editing and comment threading.

#### What was lost pre-fix

`parseParagraph` extracted `<w:p>` opening-tag attributes via discrete known-name lookups but never iterated the `w14:` namespace. Both attributes silently dropped at parse time → ~95% of w14:* token loss in document fixture (2214 of 2359 lost tokens were these two attrs).

#### How it's fixed

Plain attribute passthrough — same `XMLElement.attribute(forName:)` pattern already used by `parseComments` for comment threading (DocxReader.swift:3177). Two new optional `String` fields on `Paragraph`:

```swift
// Models/Paragraph.swift
public var w14ParaId: String?
public var w14TextId: String?

// IO/DocxReader.swift parseParagraph (with empty-as-absent guard)
if let paraIdAttr = element.attribute(forName: "w14:paraId")?.stringValue,
   !paraIdAttr.isEmpty {
    paragraph.w14ParaId = paraIdAttr
}

// Writer emits via shared openingPTag() helper with XML attribute escaping
// (mirrors every other attribute emit in Paragraph.swift)
```

#### Measured impact (document fixture, post-E)

| Preservation class | Pre-D | Post-D | Post-E | Total |
|---|---|---|---|---|
| `<w:lang>` retention | 50% | 98.89% | 98.89% | (D) +48.89 pp |
| `<w:rFonts>` retention | 88% | 98.77% | 98.77% | (D) +10.77 pp |
| `<w:noProof>` retention | 92% | 100% | 100% | (D) +8 pp |
| `<w:kern>` retention | 84% | 99.93% | 99.93% | (D) +15.93 pp |
| `w14:` retention | 5% | 10.55% | **93.98%** | (E) +83.43 pp |
| `document.xml` size loss | 16.66% | 10.95% | **8.02%** | (D+E) -8.64 pp |

#### Matrix-pin floor ratchets

- `w14:` floor: 0.04 → **0.90** (measured 93.98%, rounded down to nearest 0.05)
- `sizeLossRatio` ceiling: 0.12 → **0.10** (measured 8.02% with ~0.02 slack)

#### Tests added (4)

- `testParagraphW14AttributesPreservedThroughRoundtrip` — payload-parity for both attrs simultaneously
- `testParagraphW14ParaIdOnlyRoundTrips` — asymmetric (paraId only, no textId) — proves the two fields are independent (not a shared struct)
- `testParagraphWithoutW14AttributesEmitsNone` — negative test: no synthetic emit when source omits attrs
- `testHeaderParagraphW14AttributesPreservedThroughRoundtrip` — uniform application across body parts (header / footer / footnote / endnote share parseParagraph code path)

Suite: 686 → 690 tests pass / 0 failures / 1 skipped.

#### Defensive design (R2 review fixes)

- **XML attribute escaping**: `openingPTag()` helper routes both attribute values through `escapeXMLAttribute` even though Word's GUIDs are constrained to 8-char hex — matches the established escape discipline used by every other attribute emit in Paragraph.swift (e.g., pStyle).
- **Empty-string-as-absent guard**: `parseParagraph` rejects `w14:paraId=""` / `w14:textId=""` source attrs — these are schema-invalid per ECMA-376 ST_LongHexNumber and Word's repair path silently drops them. Treating empty as absent prevents round-trip from re-emitting invalid markup.

#### Architecture context

Sub-stack E of the `che-word-mcp-paragraph-level-content-equality` Spectra change. Completes the bundle: sub-stack D (#217 paragraph-mark rPr) + sub-stack E (#218 paragraph w14 attrs) bring `document.xml` round-trip loss from 16.66% → **8.02%**. Combined with sub-stack C (#60 run-level RunProperties), the matrix-pin `testDocumentContentEqualityInvariant` is now LOAD-BEARING across **5 preservation classes spanning run-level + paragraph-level + paragraph-mark scope** — any future regression in any class fails CI.

The remaining 8% loss is dominated by other w14:* attribute classes (e.g., w14:* on `<w:r>`) and minor canonicalization gaps — tracked as separate follow-up SDD to push toward the strong demo target「edit 一個字 → document.xml shrinks <1%」.

#### Backward compatibility

Both fields are optional (default nil). All pre-existing callers continue to work — paragraphs without source w14:* attrs emit no synthetic attributes thanks to the openingPTag's `if attrs.isEmpty` gate.

## [0.20.2] - 2026-04-27

### Added — Sub-stack D of paragraph-level content-equality (closes #217)

`ParagraphProperties` now extracts and round-trips the `<w:rPr>` direct child of `<w:pPr>` (paragraph-mark formatting per ECMA-376 §17.3.1.27 CT_PPrBase) — the rPr that controls pilcrow ¶ glyph appearance (font, size, color, language tag, kerning).

#### What was lost pre-fix

`parseParagraphProperties` only extracted typed `<w:pPr>` direct children (pStyle, jc, spacing, ind, numPr). The nested `<w:rPr>` was silently dropped at parse time — accounting for ~50% of the residual `<w:lang>` loss in the document fixture round-trip.

#### How it's fixed

Reuse `parseRunProperties(from:)` verbatim. The schema is identical to run-level CT_RPr, so all of sub-stack C's typed extraction (`RFontsProperties` 4-axis, `<w:noProof>`, `<w:kern>`, `LanguageProperties` 3-axis) and raw passthrough (`rawChildren` for `w14:*` effects like `<w14:textOutline>`, `<w14:glow>`, `<w14:textFill>`) come for free. Zero schema duplication.

```swift
// New field on ParagraphProperties (Models/Paragraph.swift)
public var markRunProperties: RunProperties?

// Parser extension (IO/DocxReader.swift parseParagraphProperties)
if let markRPr = element.elements(forName: "w:rPr").first {
    props.markRunProperties = parseRunProperties(from: markRPr)
}

// Writer emits inside <w:pPr>...</w:pPr> with empty-gate discipline
if let markProps = markRunProperties, !markProps.toXML().isEmpty {
    parts.append("<w:rPr>\(markProps.toXML())</w:rPr>")
}
```

#### Measured impact (document fixture, post-D)

| Preservation class | Pre-D | Post-D | Improvement |
|---|---|---|---|
| `<w:lang ` retention | 50% | **98.89%** | +48.89 pp |
| `<w:rFonts>` retention | 88% | 98.77% | +10.77 pp |
| `<w:noProof>` retention | 92% | 100% | +8 pp |
| `<w:kern>` retention | 84% | 99.93% | +15.93 pp |
| `document.xml` size loss | 16.66% | **10.95%** | -5.71 pp |

#### Matrix-pin floor ratchets

`testDocumentContentEqualityInvariant` ratchets in lockstep:
- `<w:lang ` floor: 0.45 → **0.95**
- `<w:rFonts` floor: 0.85 → **0.95**
- `<w:noProof` floor: 0.90 → **0.95**
- `<w:kern ` floor: 0.80 → **0.95**
- `sizeLossRatio` ceiling: 0.175 → **0.12**
- `w14:` floor unchanged (0.04) — sub-stack E (#218) ratchets to 0.95

Any future regression in run-level OR paragraph-level RunProperties handling now fails the matrix-pin.

#### Tests added (4)

- `testParagraphMarkRunPropertiesPreservedThroughRoundtrip` — payload-parity for `<w:lang>` 3-axis with structural assertion that emission stays inside `<w:pPr>`
- `testParagraphMarkRFontsFourAxisPreservedThroughRoundtrip` — 4-axis font preservation for pilcrow CJK glyph
- `testParagraphMarkW14NamespaceEffectsPreservedAsRawChildren` — `<w14:textOutline>` raw-children passthrough in pPr context
- `testParagraphWithoutMarkRunPropertiesEmitsNoRPr` — negative test with full-pPr range-slicing assertion (catches synthetic empty `<w:rPr>` after typed children)

Suite: 682 → 686 tests pass / 0 failures / 1 skipped.

#### Architecture context

Sub-stack D of the `che-word-mcp-paragraph-level-content-equality` Spectra change (bundles #217 + #218). The cross-cutting matrix-pin established in sub-stack C is ratcheted, not duplicated — the architectural principle "if not typed, preserve as raw" extends from run-level (sub-stack C) to paragraph-mark level (sub-stack D). Sub-stack E (#218) will extend to paragraph w14:paraId/textId attributes, completing the path to `< 5%` round-trip loss.

#### Backward compatibility

`markRunProperties` is optional (default nil). All pre-existing callers continue to work — paragraphs without source pPr/rPr emit no synthetic empty wrappers thanks to the writer's `!inner.isEmpty` gate.

## [0.20.1] - 2026-04-27

### Fixed — Sub-stack C-CONT of #212/#59/#60: trim `recognizedRprChildren` to actually-extracted set

The sub-stack C 6-AI verify (run on v0.20.0) returned mixed verdicts:
- R1 PASS (no warnings)
- R2 PASS-WITH-WARNINGS (P2 same finding)
- R5 PASS-WITH-WARNINGS but escalated finding to P0
- Codex BLOCK on the same P0 + 3 NEW P1

**Triple-confirmed P0** (R2 + R5 + Codex independently): `recognizedRprChildren` Set in `parseRunProperties` listed ~16+ rPr child kinds as "recognized" but parseRunProperties had NO extraction for them. Result: silent drop on read because they neither become typed fields NOR get captured into `rawChildren`.

**Affected elements** (all very common in real-world Word documents):
- `<w:spacing>` (character spacing — typeset documents)
- `<w:caps>` / `<w:smallCaps>` (small-caps formatting)
- `<w:position>` (vertical position offset)
- `<w:shd>` (run-level shading / highlighting)
- `<w:bdr>` (run-level border)
- `<w:em>` (CJK emphasis marks)
- `<w:effect>` (text effects: shimmer, blink, etc.)
- `<w:vanish>` / `<w:specVanish>` / `<w:webHidden>` (visibility flags)
- `<w:outline>` / `<w:shadow>` / `<w:emboss>` / `<w:imprint>` (legacy text effects)
- `<w:snapToGrid>` / `<w:fitText>` (layout flags)
- `<w:rtl>` (right-to-left direction)
- `<w:bCs>` / `<w:iCs>` / `<w:dstrike>` (complex-script + double-strikethrough variants)

#### Fix

Trimmed `recognizedRprChildren` to ONLY actually-typed-extracted-or-emitted kinds: `rStyle, b, i, u, strike, sz, szCs, rFonts, color, highlight, vertAlign, noProof, kern, lang, rPrChange`. Everything else falls through to `rawChildren` and round-trips byte-equivalent via the writer's rawChildren replay.

`szCs` retained in set because the writer typed-emits it via `fontSize` (Run.swift:259) — including in rawChildren would cause double emission. `rPrChange` retained because typed-handled at the run level (parseRPrChangeFromRunInline at DocxReader.swift:1532+).

#### Round-trip size impact (additional improvement)

Document fixture `document.xml`:
- Pre-fix v0.19.x: 32% loss
- Sub-stack C v0.20.0: 17.75% loss (improvement of 14.25 pp from typed-rPr extraction)
- **Sub-stack C-CONT v0.20.1: 16.66% loss** (additional 1.09 pp from rawChildren capture of previously-silent-dropped elements)

Matrix-pin `testDocumentContentEqualityInvariant` floor tightened from 0.19 → 0.175 to reflect new baseline. Future paragraph-mark rPr fix (out-of-scope) should drop loss to < 5%.

### Deferred (sub-stack C-CONT MAY-tier — Codex P1, separate follow-up SDD)

- **Schema-order rawChildren tail-append** (Codex P1) — `rawChildren` are tail-appended after typed children, but ECMA-376 CT_RPr has schema-order constraints. `<w:b/><w14:textOutline/><w:i/>` becomes `<w:b/><w:i/>...<w14:textOutline/>`. Word tolerates; schema-strict validators may flag. Requires bigger refactor (preserve child-event list with source order). Tracked.
- **`characterSpacing` / `textEffect` parser-side gap** — typed fields exist on `RunProperties` (Run.swift:115-116) and are typed-emitted by toXML, but parseRunProperties has NO extraction. Source `<w:spacing>` / `<w:effect>` now correctly fall through to rawChildren (post-trim), but the typed setters are no-ops for source-loaded docs. Add typed extraction OR remove the typed fields. Tracked.
- **`eastAsianLayout` / `oMath`** in rawChildren — fall through correctly post-trim. Schema-order concern same as above.
- **Static `recognizedRprChildren` Set** (Codex P2) — currently constructed per parseRunProperties call; converting to `static let` would eliminate hot-path allocation. Performance optimization, no correctness impact.
- **Ratio-floor maintenance** (Codex P1) — current matrix-pin floors are calibrated to baseline; future ratchets need explicit follow-up. Add a `// TODO: ratchet floor when paragraph-mark rPr lands` comment per floor + spec follow-up SDD.

### Methodology lesson (6th refinement)

R2 found this as P2 ("inline comment is false; pre-existing parity gap, not regression"). R5 escalated to P0 by recognizing the affected elements are common (`<w:caps>`, `<w:spacing>`, etc.). Codex confirmed the P0 with code trace + identified 3 additional P1 concerns.

The methodology pattern: **a P2-graded finding from one reviewer can become P0 when another reviewer applies real-world impact lens**. Severity-grading is a function of (a) bug presence + (b) blast radius. Use 6-AI verify's diversity to surface the maximum blast radius for each bug class.

### Spectra change

Ships sub-stack C-CONT of `che-word-mcp-issue-58-59-60-document-content-preservation`. After this hotfix, sub-stack C's #60 closure is verified clean for the ACTUAL field-loss audit scope. Out-of-scope items (paragraph-mark rPr + w14:paraId/textId + Codex P1s) tracked as separate follow-up SDD.

## [0.20.0] - 2026-04-27

### Added — Sub-stack C of #212/#59/#60 (closes #60 RunProperties field-loss audit)

Sub-stack C is the architectural completion of the "if not typed, preserve as raw" principle that started in sub-stack A (#212 BodyChild) and continued in sub-stack B (#59 WhitespaceOverlay). This release adds typed RunProperties fields for rFonts (4-axis), noProof, kern, and lang — plus a generic `rawChildren` passthrough for unrecognized direct rPr children (e.g., `<w14:textOutline>`, `<w14:textFill>`, `<w14:glow>`). The matrix-pin gains preservation-class-3 assertions making it LOAD-BEARING for any future RunProperties regression.

#### #60 root cause

`RunProperties.fontName: String?` collapsed the 4-axis `<w:rFonts w:ascii=".." w:hAnsi=".." w:eastAsia=".." w:cs="..">` into a single value. ECMA-376 §17.3.2 RPrBase distinguishes Latin (`w:ascii`), High-ANSI (`w:hAnsi`), East-Asian (`w:eastAsia`), and Complex Script (`w:cs`) font assignments because different scripts may need different fonts (e.g., Times New Roman for Latin + DFKai-SB for traditional Chinese eastAsia + Mangal for Devanagari cs). Pre-fix: parser captured ascii into fontName; writer emitted all 4 axes with that single value. Round-trip silently replaced eastAsia/cs fonts with the ascii value.

Plus `<w:noProof/>`, `<w:kern w:val="32"/>`, `<w:lang w:val="..">` (3-axis), and w14:* effects (`<w14:textOutline>`, `<w14:textFill>`, `<w14:glow>`, etc.) were silently dropped on read because parseRunProperties had no extraction case for them.

#### Fix

**New typed structs** in `Run.swift`:
- `RFontsProperties` — 4 axes (ascii / hAnsi / eastAsia / cs) + hint
- `LanguageProperties` — 3 axes (val / eastAsia / bidi)

**RunProperties extensions**:
- `var rFonts: RFontsProperties?` — when set, takes precedence over legacy `fontName`
- `var noProof: Bool = false`
- `var kern: Int?`
- `var lang: LanguageProperties?`
- `var rawChildren: [RawElement]?` — unrecognized direct rPr children (matches `Run.rawElements` pattern from v0.14.0/#52)

**Backward compatibility**: legacy `fontName: String?` retained. When `rFonts` is nil and `fontName` is set, writer emits 4-axis with same value (current behavior). When `rFonts` is set, writer emits per-axis values. parseRunProperties mirrors `rFonts.ascii → fontName` for legacy callers.

**parseRunProperties** in `DocxReader.swift:2228` extended with extraction for the new fields plus a `recognizedRprChildren` Set covering 30+ typed rPr kinds; collects unrecognized direct rPr children into `rawChildren`.

**RunProperties.toXML()** emits new typed fields in ECMA-376 source order, then replays `rawChildren` after typed children but before closing `</w:rPr>`.

#### Matrix-pin extension (§3.9 — LOAD-BEARING)

`testDocumentContentEqualityInvariant` extended with preservation-class-3 ratio-floor assertions for `<w:rFonts>` (0.85), `<w:noProof>` (0.90), `<w:lang>` (0.45), `<w:kern>` (0.80), `w14:*` (0.04). Floors calibrated to current measured baseline; ANY regression in run-level rPr preservation trips the matrix-pin.

#### Out-of-scope (revealed by matrix-pin, separate follow-up)

The matrix-pin uncovered two pre-existing bugs that are NOT in #60 scope:

1. **`ParagraphProperties` lacks `markRunProperties` field** — the `<w:pPr><w:rPr>...</w:rPr></w:pPr>` (paragraph-mark formatting controlling pilcrow appearance) is silently dropped at parse time. Accounts for ~50% of `<w:lang>` loss in document fixture round-trip.
2. **`Paragraph` parser doesn't preserve `w14:paraId`/`w14:textId`** attributes on `<w:p>` (Word's revision-tracking GUIDs). Accounts for ~95% of w14:* token loss (2214 of 2359 tokens are these two attributes).

Both tracked as follow-up SDD. The ratio-floor assertions stay load-bearing for sub-stack C scope while not blocking on these out-of-scope drops.

#### Round-trip size impact

Document fixture `document.xml`:
- Pre-fix (v0.19.x): 1473896 → 1006805 bytes (32% loss)
- Post-sub-stack-C: 1473896 → 1212279 bytes (17.75% loss — improvement of 14.25 percentage points)
- Future paragraph-mark rPr fix (out-of-scope) should drop loss to < 5%

### Tests

3 new tests in `Tests/OOXMLSwiftTests/Issue58_60ContentPreservationTests.swift`:

- `testRFontsFourAxisPreservedThroughRoundtrip` (§3.1 — 4-axis preservation)
- `testNoProofAndKernPreservedThroughRoundtrip` (§3.2 — typed extraction for noProof + kern)
- `testW14NamespaceEffectsPreservedAsRawChildren` (§3.3 — w14:* via rawChildren passthrough)

Plus `testDocumentContentEqualityInvariant` matrix-pin extended with §3.9 + §3.11 (preservation-class-3 ratio floors + size sanity check).

Suite total: 682 tests pass / 1 skipped / 0 failures (679 sub-stack B-CONT-2-CONT baseline + 3 new sub-stack C tests).

### API additions (v0.20.0, additive — no breaking change vs v0.19.13)

- `public struct RFontsProperties: Equatable` (4 axes + hint)
- `public struct LanguageProperties: Equatable` (3 axes)
- `public var RunProperties.rFonts: RFontsProperties?`
- `public var RunProperties.noProof: Bool`
- `public var RunProperties.kern: Int?`
- `public var RunProperties.lang: LanguageProperties?`
- `public var RunProperties.rawChildren: [RawElement]?`

Legacy `RunProperties.fontName: String?` kept and behavior preserved for callers that don't use the new `rFonts` field.

### Spectra change

This release ships sub-stack C of `che-word-mcp-issue-58-59-60-document-content-preservation`. Closes #60 (RunProperties field-loss audit) and the cross-cutting matrix-pin (`testDocumentContentEqualityInvariant`). The architectural completion of the "if not typed, preserve as raw" principle.

## [0.19.13] - 2026-04-27

### CRITICAL HOTFIX — Sub-stack B-CONT-2-CONT: revert TIER-0 over-fix that broke `<w:del>` round-trip

The sub-stack B-CONT-2 6-AI verify (run on v0.19.12) returned BLOCK with **R2 + R5 INDEPENDENTLY confirming** a critical content-loss bug introduced by v0.19.12's TIER-0 fix. v0.19.12 silently strips `<w:del>` deleted-text content on every round-trip — affects ALL tracked-change documents with deletions.

#### Bug analysis

v0.19.12 added `"delText"` to `parseRun`'s `recognizedRunChildren` Set to fix R5's prior P0-1 (delTextCounter desync via 2x advance). This was mechanically correct for the counter desync but broke a load-bearing invariant in the writer:

- Pre-v0.19.12: parseRun captured `<w:delText>` into `Run.rawElements`. Writer's gate at `Paragraph.swift:787` (`!run.text.isEmpty || (run.rawElements?.isEmpty ?? true)`) evaluated `false || false` → SKIP synthetic emission. Then `for raw in rawElements { xml += raw.xml }` emitted `<w:delText>content</w:delText>` verbatim. ONE emission, content preserved. (R5's prior P0-2 was correctly falsified for this state.)
- v0.19.12 (BROKEN): added "delText" to recognizedRunChildren → rawElements stayed empty. Writer's gate evaluated `false || true` → TRUE → emit synthetic `<w:delText xml:space="preserve">{run.text}</w:delText>` where run.text="" (parseRun's `<w:t>` loop never sees delText). Output: empty `<w:delText></w:delText>` with content destroyed.

The §2.33 test only counted opening tags (1=1 pre/post), and §2.34 only checked in-memory `Revision.originalText` (populated by the explicit `<w:del>` loop, independent of run.text). Both passed falsely.

#### Fix

Reverted "delText" from `recognizedRunChildren` (back to `["rPr", "t", "drawing", "oMath", "oMathPara"]`). Added `includeDelText: Bool = true` parameter to `advanceWhitespaceCounter(forSkippedXML:)`. parseRun's rawElements loop passes `includeDelText: false` when `localName == "delText"` — the explicit `<w:del>` loop already advances delTextCounter for each delText, so this prevents the double-advance without removing delText from rawElements (which the writer needs).

#### Methodology lesson (5th refinement)

Sub-stack A: matrix-pin needs symmetric assertions across container variants.
Sub-stack B: design ≠ fixtures with real content.
Sub-stack B-CONT: real-world OOXML content classes must be IN fixtures.
Sub-stack B-CONT-2: when adding a counter-advance helper at "all" raw-capture sites, audit ALL `xmlString` references INCLUDING parseRun's own `rawElements` path.
**Sub-stack B-CONT-2-CONT (now)**: when fixing a counter-desync via "skip the element from raw-capture path", verify the WRITER still has access to the element's content via SOMEWHERE — load-bearing invariants in protective gates can be silently broken by upstream changes. Tests must assert end-to-end content preservation, not opening-tag counts or in-memory state.

The §2.33 test was retained from B-CONT-2 as a regression guard for the writer-gate invariant — it should have caught the regression but missed it because the assertion was too narrow. New test `testDelTextContentPreservedThroughRoundTrip` (B-CONT-2-CONT) asserts the actual deleted-text content survives round-trip.

### Tests

1 new test in `Tests/OOXMLSwiftTests/Issue58_60ContentPreservationTests.swift`:

- `testDelTextContentPreservedThroughRoundTrip` (B-CONT-2-CONT — content-preservation guard, not just opening-tag count)

Suite total: 679 tests pass / 1 skipped / 0 failures (678 sub-stack B-CONT-2 baseline + 1 new content guard).

### Severity

**v0.19.12 must NOT be used in production**. Affects all `<w:del>` round-trips. v0.19.13 closes the regression.

### Spectra change

Ships sub-stack B-CONT-2-CONT of `che-word-mcp-issue-58-59-60-document-content-preservation`. Sub-stack C (#60 RunProperties audit) ships next as v0.20.0 + v3.14.0.

## [0.19.12] - 2026-04-27

### Fixed — Sub-stack B-CONT-2 of #212/#59/#60: close delText counter desync + 5 missed raw-capture sites

The sub-stack B-CONT 6-AI verify ([#59 comment 4324076688](https://github.com/PsychQuant/che-word-mcp/issues/59#issuecomment-4324076688)) returned BLOCK with 4-reviewer convergence on:

#### B-CONT-2 TIER-0 — `<w:delText>` counter desync (R5 finding, partial)

**R5's prediction (P0-1 confirmed)**: parseRun's `recognizedRunChildren = ["rPr", "t", "drawing", "oMath", "oMathPara"]` did NOT include `"delText"`. When parseRun was called for a `<w:r>` inside `<w:del>`:
1. Explicit delText loop at `DocxReader.swift:970-993` advanced `delTextCounter` by 1 per delText
2. parseRun's rawElements loop at line 1849-1865 ALSO captured delText into `Run.rawElements`, AND called `advanceWhitespaceCounter` → advanced `delTextCounter` AGAIN

Result: `delTextCounter = 2N` instead of `N`. Every subsequent whitespace `<w:delText>` query landed at wrong index → silent loss for documents with multiple `<w:del>` blocks.

**R5's prediction (P0-2 falsified by code trace)**: R5 also predicted writer-side duplicate emission (`<w:del>` containing `"abc"` → writer producing `<w:delText>abc</w:delText><w:delText>abc</w:delText>`). Test §2.33 confirmed this DOESN'T happen — writer's gate at `Paragraph.swift:787` (`!run.text.isEmpty || (run.rawElements?.isEmpty ?? true)`) skips the explicit `<w:delText>` emission when rawElements covers it. Devil's Advocate found a real bug (P0-1) but mis-graded the severity (P0-2 was false). Test §2.33 retained as regression guard for the writer-gate invariant.

**Fix**: added `"delText"` to `recognizedRunChildren` Set at `DocxReader.swift:1847`. parseRun's rawElements loop now skips delText (already captured by explicit loop). Test §2.34 (`testDeleteTextCounterStaysSyncedAcrossMultipleDels`) GREEN.

#### B-CONT-2 TIER-1 — 5+ missed raw-capture counter-desync sites

B-CONT instrumented 7 raw-capture sites; sub-stack B-CONT verify (R2 + Codex) found 5 missed siblings:

- `parseContainerChildBodyChildren` raw fallback (Codex P0): unrecognized container body-level children with inner `<w:t>` desynced counter
- `parseHyperlink` rawChildren branch (R2 P0): hyperlinks with nested non-`<w:r>` children (e.g., `<w:fldSimple>`)
- `parseFieldSimple` non-`<w:r>` silent skip (R2 P0): also independent content-loss bug; minimum fix: counter advance
- `parseParagraph` `case "smartTag"` / `"customXml"` / `"dir"` / `"bdo"` raw-carriers (R2 P0): all four typed raw-carrier blocks

**Fix**: added `Self.advanceWhitespaceCounter(forSkippedXML: ...)` call at each missed site (5 sites covering 8 cases counting the 4 paragraph raw-carrier branches). 3 representative tests (§2.36-§2.38) cover container-raw-fallback + hyperlink-raw-children + smartTag classes.

### Tests

5 new tests in `Tests/OOXMLSwiftTests/Issue58_60ContentPreservationTests.swift`:

- `testDelTextEmittedExactlyOncePerSourceElement` (B-CONT-2 TIER-0 — R5 P0-2 regression guard for writer-gate)
- `testDeleteTextCounterStaysSyncedAcrossMultipleDels` (B-CONT-2 TIER-0 — R5 P0-1 actual bug)
- `testWhitespaceOverlayContainerRawFallbackDoesNotDesyncCounter` (B-CONT-2 TIER-1 — Codex P0)
- `testWhitespaceOverlayHyperlinkRawChildrenDoesNotDesyncCounter` (B-CONT-2 TIER-1 — R2 P0)
- `testWhitespaceOverlaySmartTagDoesNotDesyncCounter` (B-CONT-2 TIER-1 — R2 P0, representative)

Plus helper `countDelTextElements(in:)` for §2.33's writer-output verification.

Suite total: 678 tests pass / 1 skipped / 0 failures (673 sub-stack B-CONT baseline + 5 B-CONT-2 new tests).

### Methodology lesson (4th refinement, partially confirmed)

R5's "Devil's Advocate worst-case" prediction was 50% accurate on this round: P0-1 (counter desync) was a real bug; P0-2 (writer-side duplicate emission) was a false alarm caught by the writer-gate invariant. **Methodology refinement**: adversarial reviewers can correctly identify a bug class but mis-grade severity by missing protective gates elsewhere in the codebase. Verify-cycle response should TEST predictions (not assume them) — this saved us from a misframed BLOCK and added a regression guard for the writer-gate behavior.

The actual recurring pattern remains: each sub-cycle compresses the prior cycle's blind spot. B-CONT instrumented 7 raw-capture sites; B-CONT-2 found 5+ siblings of the same class. Long-term fix is the central raw-capture helper (§2.43, deferred) but matrix-pin fixture upgrades (§2.44, deferred) and sub-stack C content-equality matrix-pin extensions (§2.45/§2.46, deferred to sub-stack C scope) should catch future regressions of this class.

### Deferred (B-CONT-2 TIER-2, MAY-tier)

- §2.43 Central raw-capture helper refactor — high-value but adds touchpoint risk; future additions still require manual call. Tracked.
- §2.44 `buildAllPartsWhitespaceFixture` upgrade with real-world content classes — sterile fixture remains; per-test class coverage suffices. Long-term consolidation tracked.
- §2.45 / §2.46 Container-part + delText parity in matrix-pin — sub-stack C scope addition.
- Sub-stack B-CONT MAY-tier: static state concurrency hazard (R5 + Codex P1, deferred), single-quoted `xml:space='preserve'` (R5 P2, Word doesn't emit), perf gate (Codex P2, tracked).

### API additions (v0.19.12, additive — no breaking change vs v0.19.11)

No new public API. Only internal change: `recognizedRunChildren` includes `"delText"`.

### Spectra change

Ships sub-stack B-CONT-2 of `che-word-mcp-issue-58-59-60-document-content-preservation`. Sub-stack C (#60 RunProperties audit) ships next as v0.20.0 + v3.14.0.

## [0.19.11] - 2026-04-27

### Fixed — Sub-stack B-CONT of #212/#59/#60: close 4 P0 + 3 P1 from sub-stack B 6-AI verify

The sub-stack B 6-AI verify ([#59 comment 4323956207](https://github.com/PsychQuant/che-word-mcp/issues/59#issuecomment-4323956207)) returned BLOCK with 4-reviewer convergence on a P0 counter-desync class (R2 Logic + R5 Devil's Advocate + Codex). Two root causes converge to the same observable bug (recovered whitespace lands on wrong element OR is silently lost):

#### B-CONT P0 root cause A — prefix-match collision (R2 + R5 + Codex)

`WhitespaceOverlay.swift:54`'s `xml.range(of: "<w:t", ...)` was a prefix match. It also fired on `<w:tab>`, `<w:tabs>`, `<w:tbl>`, `<w:tblPr>`, `<w:tblGrid>`, `<w:tblW>`, `<w:tc>`, `<w:tcPr>`, `<w:tcW>`, `<w:tr>`, `<w:trPr>`, `<w:trHeight>`, `<w:tblBorders>`, `<w:tcBorders>`, `<w:tblCellMar>`, `<w:tblLayout>`, `<w:tblLook>`, `<w:tblStyle>`, etc. The DOM walker `element.elements(forName: "w:t")` is exact-match. Counter desynced immediately in any document with tables or tabs (basically every real Word file, including the document fixture).

R5's empirical probe: `<w:tab/> + <w:t xml:space="preserve">     </w:t> + <w:t>after</w:t>` → overlay records whitespace at index 2; parseRun queries index 1 (DOM doesn't see `<w:tab/>` as `<w:t>`) → nil → whitespace LOST.

**Fix**: tag-name boundary check after matching `<w:t` — only count when next char is `>`, ` `, `\t`, `\n`, `\r`, or `/`. Same boundary check applied to the new `countWtElements` and `countDelTextElements` helpers.

#### B-CONT P0 root cause B — skipped raw subtrees (Codex + R2)

When a parsed structure is stored as raw XML (parser doesn't descend into it), the byte scanner still counts `<w:t>` elements inside but `parseRun` never visits them — counter desyncs per skipped subtree. Affected raw-capture sites:

- `parseAlternateContent` skips `<mc:Choice>` branch (`<mc:Fallback>` is the only branch parsed)
- `parseInsRevisionWrapper` raw-captures `<w:ins>/<w:del>/<w:moveFrom>/<w:moveTo>` wrappers with non-run children (via `hasNonRunChild` check)
- `parseBodyChildren` `.rawBlockElement` capture (sub-stack A's catch-all)
- `parseParagraph` unrecognized-child catch-all
- `parseRun` `rawElements` capture for unknown direct `<w:r>` children (e.g., nested `<mc:AlternateContent>`)

**Fix**: parser-side counter advance via new `DocxReader.advanceWhitespaceCounter(forSkippedXML:)` helper. At each raw-capture site, count `<w:t>` (and `<w:delText>`) elements in the skipped subtree's xmlString and advance both counters accordingly. Keeps scanner's source-order index in sync with parser's actual visit count.

#### B-CONT P0 secondary — pathological skip-over (R2 + R5)

Pre-fix: when prefix-match falsely fired on `<w:tbl>`, scanner searched forward for `</w:t>` and consumed the next legitimate one, swallowing real `<w:t>` elements between false-match and consumed-close. Disappears automatically once boundary check (root-cause-A fix) lands.

#### B-CONT P1 — §2.7 matrix-pin landing (R1 + Codex)

The `<w:t>` total-character parity assertion in `testDocumentContentEqualityInvariant` was a placeholder comment in sub-stack B (tasks.md §2.7 was checked done despite the assertion never landing — surfaced by R1 + Codex). New helper `sumWtElementCharCount(in:)` walks `<w:t>` elements with same boundary check as scanner, sums inner-text length. Matrix-pin now asserts equality against document fixture — catches future overlay regressions before 6-AI verify.

#### B-CONT P1 — `<w:delText>` overlay coverage (R5)

`<w:delText xml:space="preserve">[whitespace]</w:delText>` was permanently lost on read because (a) overlay only scanned `<w:t`, (b) parseRun's delText loop at `DocxReader.swift:970` read `delText.stringValue` directly with no overlay consult.

**Fix**: extended `WhitespaceOverlay` with second scanner pass for `<w:delText` (mirror of `<w:t>` scan with same boundary + xml:space + decoded-whitespace logic). Added `delTextWhitespaceByIndex` map + `delText(forElementSequenceIndex:)` accessor. Added `WhitespaceParseContext.delTextCounter`. Updated parseRun's delText loop to consult overlay when stringValue.isEmpty. Extended `advanceWhitespaceCounter(forSkippedXML:)` to also advance delTextCounter.

#### B-CONT P1 — comments trimming destroyed recovered whitespace (Codex)

`parseComments` at `DocxReader.swift:2978` called `text.trimmingCharacters(in: .whitespacesAndNewlines)` — destroyed recovered overlay text for any whitespace-only comment AND silently stripped meaningful leading/trailing whitespace from regular comments.

**Fix**: removed the trim. Safe because the XPath walk only reads `<w:t>` inner content; never includes incidental XML pretty-printing whitespace between sibling tags.

#### B-CONT P1 — entity-encoded whitespace not recognized (R5)

Scanner's `inner.allSatisfy({ $0.isWhitespace })` ran on RAW XML bytes — `&#x09;&#x09;` (two tabs) sees `&`, `#`, `x`, `0`, `9` which aren't `Character.isWhitespace`, so the element wasn't stored. Foundation later decoded the entities then stripped → permanent loss.

**Fix**: new `WhitespaceOverlay.decodeXMLEntities(in:)` helper handling numeric decimal (`&#9;`), hex (`&#x09;`, `&#xA0;`), and named (`&nbsp;`) entities. Modified main + delText scanners to decode `innerText` before whitespace check. Stored value is the decoded text — parseRun consult returns proper characters.

### Tests

7 new tests in `Tests/OOXMLSwiftTests/Issue58_60ContentPreservationTests.swift`:

- `testWhitespaceOverlayPrefixMatchTabDoesNotDesyncCounter` (B-CONT P0 root-cause-A — `<w:tab/>` adjacent)
- `testWhitespaceOverlayPrefixMatchTableDoesNotDesyncCounter` (B-CONT P0 root-cause-A — empty-cell table; covers pathological skip-over too)
- `testWhitespaceOverlayMcAlternateContentDoesNotDesyncCounter` (B-CONT P0 root-cause-B — Choice/Fallback both counted but only Fallback parsed)
- `testWhitespaceOverlayInsRevisionWrapperDoesNotDesyncCounter` (B-CONT P0 root-cause-B — raw-captured `<w:ins>` with `<w:bookmarkStart>`)
- `testWhitespaceOnlyCommentPreservedNotTrimmed` (B-CONT P1 Codex — comment trim fix)
- `testEntityEncodedWhitespacePreserved` (B-CONT P1 R5 — `&#x09;&#x09;` decode)
- `testDeleteTextWhitespaceRoundTrips` (B-CONT P1 R5 — `<w:delText>` overlay coverage)

Plus `testDocumentContentEqualityInvariant` extended with §2.23 `<w:t>` total-character parity matrix-pin.

Suite total: 673 tests pass / 1 skipped / 0 failures (666 sub-stack B baseline + 7 B-CONT new tests).

### Methodology lesson

Sub-stack A taught: matrix-pin needs symmetric assertions baked in from design (across container variants). Sub-stack B taught: matrix-pin baked in from design ≠ matrix-pin fixtures with real content (sterile fixtures hid every P0). Sub-stack B-CONT confirms: real-world OOXML content classes (tables, alternate-content, revision wrappers, entity-encoded characters) must be IN the fixtures, not separate test files. Each sub-cycle compresses the prior cycle's blind spot into a tighter design discipline.

### Deferred (B-CONT MAY-tier — P1/P2 not closed)

- Static state concurrency hazard (R5 + Codex P1) — `currentWhitespaceContext` is unsynchronized process-wide state. Documented constraint; works only because DocxReader is single-threaded by convention. Larger refactor (~30-line change) to thread context as parameter through 11 parseRun call sites. Tracked for follow-up SDD.
- Single-quoted `xml:space='preserve'` (R5 P2) — not emitted by Word's serializer; documented as accepted limitation.
- Performance gate (Codex P2) — no fixture benchmark for byte-scan cost. Tracked.

### API additions (v0.19.11, additive — no breaking change vs v0.19.10)

All `internal`. No public API surface change.

- `WhitespaceOverlay.delText(forElementSequenceIndex:)`
- `WhitespaceOverlay.countWtElements(in:)`
- `WhitespaceOverlay.countDelTextElements(in:)`
- `WhitespaceOverlay.decodeXMLEntities(in:)`
- `DocxReader.advanceWhitespaceCounter(forSkippedXML:)`
- `DocxReader.WhitespaceParseContext.delTextCounter`

### Spectra change

This release ships sub-stack B-CONT of `che-word-mcp-issue-58-59-60-document-content-preservation`. Sub-stack C (#60 RunProperties audit) ships next as v0.20.0 + v3.14.0.

## [0.19.10] - 2026-04-27

### Fixed — Sub-stack B of #212/#59/#60: WhitespaceOverlay for Foundation XMLDocument parser limitation

Closes [PsychQuant/che-word-mcp#59](https://github.com/PsychQuant/che-word-mcp/issues/59) — Foundation `XMLDocument` strips whitespace-only `<w:t xml:space="preserve">[whitespace]</w:t>` text node `stringValue` to "" regardless of the `xml:space` attribute AND regardless of `XMLNode.Options.nodePreserveWhitespace` parse option. This is a structural limitation of Foundation's libxml2-backed parser on macOS, not a configuration bug — verified by isolated probe in [#59 diagnosis](https://github.com/PsychQuant/che-word-mcp/issues/59).

The probe on the document fixture confirmed: source has 346 whitespace-only `<w:t>` elements (683 chars total); pre-fix Reader recovered 190 (349 chars). 334 chars silently lost on read alone — exactly matching the issue's reported round-trip loss.

#### Architectural approach: pre-parse byte-stream overlay (NOT parser swap)

`WhitespaceOverlay` (new type at `Sources/OOXMLSwift/IO/WhitespaceOverlay.swift`) does a pre-parse byte-stream scan over raw OOXML XML bytes. For each `<w:t xml:space="preserve">[whitespace]</w:t>` element encountered in DOM document order, it records the whitespace content keyed by element sequence index. `parseRun` (and `parseComments`) consult the overlay when `t.stringValue.isEmpty` to recover the lost whitespace bytes.

**Why not switch parsers**: 1-2 weeks of work + new dependency + affects all 10 `XMLDocument(data:)` call sites in DocxReader.swift. Whitespace overlay is contained, surgical, and follows the same architectural pattern as `WordDocument.modifiedParts` overlay (the v0.13.0 byte-preservation architecture).

#### Per-part WhitespaceParseContext

Each of the 6 `<w:t>`-bearing parts (`document.xml`, `header*.xml`, `footer*.xml`, `footnotes.xml`, `endnotes.xml`, `comments.xml`) gets its own `WhitespaceParseContext` (overlay + monotonic per-`<w:t>` counter). `DocxReader.withWhitespaceContext(_:_:)` sets the active context for the duration of a part-parse via static state + defer-cleanup. This avoids threading `inout` parameters through 8 `parseRun` call sites.

`parseRun` consults the active context for each `<w:t>` element. If the context is non-nil and `t.stringValue` is empty, the overlay's recovered text replaces it; if non-empty, the original is used; counter advances either way. `parseComments` does its own XPath walk over `<w:t>` nodes (doesn't go through `parseRun`), so it has the same overlay-consult logic inline.

#### Methodology lesson — comprehensive matrix-pin from design

Sub-stack A's 4 sub-cycles (A → A-CONT → A-CONT-2 → A-CONT-3) demonstrated that matrix-pins added reactively to verify findings always lag the bug by one round. Sub-stack B's matrix-pin test (`testWhitespacePreservedAcrossAllSixPartTypes`) exercises ALL 6 part types in a single fixture from the start — body + header1 + footer1 + footnotes + endnotes + comments — so the convergence cycle is shorter from design.

Pre-implementation: 6 RED assertions in 1 fixture. Post-implementation: 6 GREEN assertions. The next-round verify can't surface symmetric-sibling regressions because all 6 are exercised by the same test.

### Tests

- 2 new tests in `Tests/OOXMLSwiftTests/Issue58_60ContentPreservationTests.swift`:
  - `testWhitespaceOnlyTextRunsRoundTripInBody` (#59 P0 — body-level whitespace recovery isolated)
  - `testWhitespacePreservedAcrossAllSixPartTypes` (#59 cross-part matrix-pin — all 6 part types in one fixture)
- Suite total: 666 tests pass / 1 skipped / 0 failures (664 sub-stack A baseline + 2 sub-stack B new tests)

### API additions (v0.19.10, additive — no breaking change vs v0.19.9 contract)

- `internal struct WhitespaceOverlay` (new file `Sources/OOXMLSwift/IO/WhitespaceOverlay.swift`)
- `internal final class DocxReader.WhitespaceParseContext`
- `internal static var DocxReader.currentWhitespaceContext: WhitespaceParseContext?`
- `internal static func DocxReader.withWhitespaceContext<T>(_:_:)`
- All `internal` — no public API surface change.

### Spectra change

This release ships sub-stack B of `che-word-mcp-issue-58-59-60-document-content-preservation`. Sub-stack C (#60 RunProperties audit) ships next as v0.20.0 + v3.14.0. Sub-stack A's deferred A-CONT-4 follow-ups (paragraph-level container delete state-inconsistency + body SDT recursion asymmetry + insertBookmark perf) are tracked but out of scope for sub-stack B/C.

## [0.19.9] - 2026-04-27

### Fixed — Sub-stack A-CONT-3 of #212 (correctness regression + API symmetry from A-CONT-2 verify)

The sub-stack A-CONT-2 6-AI verify ([report](https://github.com/PsychQuant/che-word-mcp/issues/58#issuecomment-4323715199)) returned BLOCK with 3 P0 + 2 P1 + 4 P2 (3 of 4 reviewers concur — R2 Logic + R5 Devil's Advocate + Codex; R1 Requirements PASS). Maintainer authorized MUST + SHOULD tier scope (3 P0); P1 + P2 deferred.

This is sub-cycle 4 for #212 (A → A-CONT → A-CONT-2 → A-CONT-3). Same trajectory as R5 → R5-CONT-4 (5 sub-cycles for #56).

#### A-CONT-3 P0 #1 — `deleteBookmark` dirty-key path mismatch (silent correctness regression)

`Document.swift:2067, 2073` did `modifiedParts.insert(headers[i].fileName)` — inserting BASENAME (`"header1.xml"`). `Header.fileName` returns BASENAME per `Header.swift:193`. The writer's overlay-mode dirty-gate at `DocxWriter.swift:141` checks `dirty.contains("word/\(header.fileName)")` — looks for FULL PATH (`"word/header1.xml"`). **The format mismatch meant the writer's overlay-mode SKIPPED re-emitting the modified header — the deletion succeeded in-memory but never persisted to disk.** Same bug for footers. Footnotes/endnotes paths used the correct `"word/footnotes.xml"` / `"word/endnotes.xml"` constants.

Triple-confirmed by R2 + R5 + Codex. R2 grep confirmed every other Document.swift callsite uses the correct `"word/\(headers[i].fileName)"` form (lines 464, 475, 1116, 1125, 1192, 1212, 1228, 1245, 1264, 1280) — A-CONT-2's new code was the lone exception.

Fix: 2-line change to use `"word/\(headers[i].fileName)"` and `"word/\(footers[i].fileName)"`. Test `testDeleteBookmarkInHeaderPersistsToDisk` proves the deletion now reaches disk after roundtrip.

#### A-CONT-3 P0 #2 — `getBookmarks()` skipped paragraph-level container bookmarks (UX regression)

A-CONT-2's `collectBodyLevelBookmarkNamesRecursive` deliberately skipped `.paragraph` cases (its job was body-level markers). For container parts, only that helper was called — paragraph-level bookmarks inside container paragraphs (`Paragraph.bookmarks`) were never surfaced to MCP `list_bookmarks`. Identical UX bug to original #212. Paragraph-level bookmarks in headers are MORE common than body-level — the A-CONT-2 closure delivered the LESS common case.

Fix: new `collectAllBookmarksFromContainer` helper handles both `.paragraph(let para)` (walking `para.bookmarks`) AND `.bookmarkMarker` AND recurses into `.contentControl(_, let inner)`. Replaces `collectBodyLevelBookmarkNamesRecursive` for container paths in `getBookmarks()`. Body iteration still uses the prior structure for paragraph-index semantics. Test `testGetBookmarksSurfacesContainerParagraphLevelBookmarks` proves coverage.

#### A-CONT-3 P0 #3 — `insertBookmark` cross-part duplicate detection

`Document.insertBookmark` at `Document.swift:1977-1994` only walked `body.children` for duplicate detection. After A-CONT-2, a TOC anchor named `_Toc12345` living in a header survived `insertBookmark(name: "_Toc12345")` because the scan missed it — silently produced a duplicate-named bookmark, breaking the global-name uniqueness invariant.

Fix: replace the body-only loop with `Set(getBookmarks().map { $0.name })` lookup. Reuses the now-comprehensive `getBookmarks()` walker from P0 #2 — symmetric scope across getBookmarks/deleteBookmark/insertBookmark. Test `testInsertBookmarkDuplicateNameInContainerThrows` proves the symmetry.

### Tests

- 3 new tests in `Tests/OOXMLSwiftTests/Issue58_60ContentPreservationTests.swift`:
  - `testDeleteBookmarkInHeaderPersistsToDisk` (A-CONT-3 P0 #1 — proves deletion reaches disk)
  - `testGetBookmarksSurfacesContainerParagraphLevelBookmarks` (A-CONT-3 P0 #2)
  - `testInsertBookmarkDuplicateNameInContainerThrows` (A-CONT-3 P0 #3)
- Suite total: 664 tests pass / 1 skipped / 0 failures (661 A-CONT-2 baseline + 3 A-CONT-3 new tests)

### Deferred (out of A-CONT-3 scope)

Per maintainer scope decision:
- A-CONT-2 P1 #4: comments.xml coverage in getBookmarks
- A-CONT-2 P1 #5: matrix-pin negative-arm test (proves no false-pass)
- A-CONT-2 P2 #6: cross-part bookmark span end-marker orphan
- A-CONT-2 P2 #7: `paragraphIndex = -1` sentinel doc note
- A-CONT-2 P2 #9: dedicated tests for new deleteBookmark container paths

### API additions (v0.19.9, additive — no breaking change vs v0.19.8 contract)

- No new public types or signatures. `getBookmarks()` and `insertBookmark()` keep their existing call signatures; the new behavior is strictly additive (returns more, throws more on duplicates).

### Spectra change

This release ships sub-stack A-CONT-3 mini-cycle. Re-numbers planned sub-stack B → v0.19.10 + v3.13.10 (sub-stack C unchanged at v0.20.0 + v3.14.0). Sub-stack A took 4 sub-cycles (A + A-CONT + A-CONT-2 + A-CONT-3) to drain #212 — same trajectory shape as R5 → R5-CONT-4 needing 5 sub-cycles to drain #56. Each round catches what the prior matrix-pin couldn't see — methodology working as designed.

## [0.19.8] - 2026-04-27

### Fixed — Sub-stack A-CONT-2 of #212 (API-layer + SDT-recursion + matrix-pin-fixture mini-mini-cycle from A-CONT verify)

The sub-stack A-CONT 6-AI verify ([report](https://github.com/PsychQuant/che-word-mcp/issues/58#issuecomment-4323658377)) returned BLOCK with 2 P0 + 1 P1 + 1 P2 (3 of 4 reviewers concur — R2 Logic + R5 Devil's Advocate + Codex; R1 Requirements PASS). All three BLOCKs converged on the same 2 findings; R2 alone caught a third (matrix-pin regression-blindness on chosen fixture).

This is sub-cycle 3 for #212 (A → A-CONT → A-CONT-2). R5-CONT-4 took 5 sub-cycles to drain #56; same convergence-cycle pattern at work. Each round catches what the prior matrix-pin couldn't see — the methodology working as designed.

#### A-CONT-2 P0 #1 — `Document.getBookmarks()` walks container `bodyChildren`

Pre-A-CONT-2 `getBookmarks()` ([Document.swift:2122-2153](https://github.com/PsychQuant/ooxml-swift/blob/v0.19.8/Sources/OOXMLSwift/Models/Document.swift#L2122)) iterated only `for child in body.children`. Headers, footers, footnotes, endnotes were never traversed despite the A-CONT CHANGELOG claim of "body + headers + footers + footnotes + endnotes" coverage. A document-style document with TOC anchor `<w:bookmarkStart w:name="_Toc12345"/>` at body level inside `header1.xml` round-tripped preserved on disk (A-CONT P0 #1 fix) but was invisible to MCP `list_bookmarks` — same observable symptom as the original #212 P0, just in containers instead of body.

A-CONT-2 extends `getBookmarks()` to walk container `bodyChildren` across headers + footers + footnotes + endnotes. New `collectBodyLevelBookmarkNamesRecursive` helper recurses into block-level `.contentControl(_, let inner)` so SDT-nested markers are also surfaced. Container markers carry `paragraphIndex = -1` sentinel (no paragraph index in body-document sense). Removed the stale comment referencing a `getAllBookmarks()` follow-up helper that didn't exist anywhere in the codebase.

#### A-CONT-2 P0 #2 — `parseContainerChildBodyChildren` SDT recursion

Pre-A-CONT-2 the container parser handled 5 cases (`p`, `tbl`, `sectPr`, `bookmarkStart`, `bookmarkEnd`) + raw default. `parseBodyChildren` had 6 (added `sdt`). The missing `case "sdt":` in the container parser meant block-level SDTs in headers / footers / footnotes / endnotes fell through to `.rawBlockElement` — XML byte-preserved for round-trip ✓ but: (a) bookmarks inside the SDT were NOT surfaced as typed BodyChild entries; (b) `nextBookmarkId` calibration walker explicitly skipped `.rawBlockElement` so SDT-nested bookmark ids were invisible → potential id collision; (c) tables/paragraphs inside the SDT were invisible to typed-model walkers.

A-CONT-2 adds the `case "sdt":` branch mirroring `parseBodyChildren:644-679`: parses SDT metadata via `SDTParser.parseSdtPr`, recursively calls `parseContainerChildBodyChildren` for `<w:sdtContent>` children, appends `.contentControl(metadata, children: sdtChildren)`. The existing `collectBodyLevelBookmarkIds` calibration walker (DocxReader.swift:409-420) already recursed through `.contentControl(_, let inner)` from sub-stack A — so once the parser surfaces the typed `.contentControl`, calibration picks up nested ids correctly.

#### A-CONT-2 P0 #3 — Matrix-pin synthetic-fixture coverage

Pre-A-CONT-2 the `assertContainerBookmarkStartParity` matrix-pin extension was regression-blind on the document fixture: R2 Logic verified all 12 container parts (`word/header1.xml` through `header6.xml`, `word/footer1.xml` through `footer4.xml`, `word/footnotes.xml`, `word/endnotes.xml`) have **zero** `<w:bookmarkStart>` elements. The pin asserted `0=0` across every iteration — would PASS even if the A-CONT parser fix were reverted. Same shape as the R5-CONT-4 ternary anti-pattern (`XCTAssertNil(<bool> ? 1000 : nil)`): test framework that LOOKS rigorous but lacks regression sensitivity.

A-CONT-2 adds `testMatrixPinCatchesContainerBookmarkRegression` which builds a synthetic fixture with `<w:hdr>` containing 2 body-level `<w:bookmarkStart>` + matching `<w:bookmarkEnd>`, runs the same matrix-pin assertion path, asserts non-trivial parity (2=2 not 0=0). Catches future parser-asymmetry regressions for real.

#### A-CONT-2 P1 — `deleteBookmark` symmetry with `getBookmarks`

Pre-A-CONT-2 `deleteBookmark(name:)` ([Document.swift:2038-2056](https://github.com/PsychQuant/ooxml-swift/blob/v0.19.8/Sources/OOXMLSwift/Models/Document.swift#L2038)) only matched `.paragraph(...).bookmarks` — couldn't delete body-level `.bookmarkMarker` entries (or container body-level markers). After A-CONT-2 P0 #1, `getBookmarks()` lists names that the prior `deleteBookmark` would throw `BookmarkError.notFound` on — state inconsistency widened by A-CONT.

A-CONT-2 extends `deleteBookmark` with a `tryDeleteBodyLevelBookmark` helper that scans body-level `.bookmarkMarker` entries (matching by name on `.start` markers, removing matching `.end` by id), recurses into `.contentControl`, and applies across body + 4 container types. `modifiedParts` is correctly marked for the owning part (body / specific header / specific footer / footnotes / endnotes). `getBookmarks()` and `deleteBookmark()` are now fully symmetric.

### Tests

- 3 new tests in `Tests/OOXMLSwiftTests/Issue58_60ContentPreservationTests.swift`:
  - `testGetBookmarksSurfacesContainerBodyLevelMarkers` (A-CONT-2 P0 #1)
  - `testParseContainerSDTRecursionPreservesNestedBookmark` (A-CONT-2 P0 #2)
  - `testMatrixPinCatchesContainerBookmarkRegression` (A-CONT-2 P0 #3)
- Suite total: 661 tests pass / 1 skipped / 0 failures (658 A-CONT baseline + 3 A-CONT-2 new tests)

### API additions (v0.19.8, additive — no breaking change vs v0.19.7 contract)

- No new public types or signatures. `getBookmarks()` and `deleteBookmark()` keep their existing call signatures; the new behavior is strictly additive (returns more / accepts more without breaking existing callers).

### Spectra change

This release ships sub-stack A-CONT-2 mini-mini-cycle. Re-numbers planned sub-stack B → v0.19.9 / v3.13.9 (sub-stack C unchanged at v0.20.0 / v3.14.0). Sub-stack A took 3 sub-cycles (A + A-CONT + A-CONT-2) to drain #212 — same trajectory shape as R5 → R5-CONT-4 needing 5 sub-cycles to drain #56.

## [0.19.7] - 2026-04-27

### Fixed — Sub-stack A-CONT of #212 (parser asymmetry mini-cycle from sub-stack A 6-AI verify)

The sub-stack A 6-AI verify ([report](https://github.com/PsychQuant/che-word-mcp/issues/58#issuecomment-4323205184)) returned BLOCK with 2 P0 + 1 P1 + 4 P2/MEDIUM (3 of 6 reviewers PASS, 1 WARN, 1 BLOCK; BLOCK independently confirmed by R2 Logic + R5 Devil's Advocate + direct code read).

Same convergence-cycle pattern as R5-CONT-4 (issue #56): per-task gate caught #212 in `parseBodyChildren` (body.xml entry point); 6-AI verify caught the symmetric sibling in `parseContainerChildBodyChildren` (header / footer / footnote / endnote entry point) that the per-task gate missed. The matrix-pin only exercised body source; container source slipped through.

#### A-CONT P0 #1 — `parseContainerChildBodyChildren` mirrors `parseBodyChildren` branches

`DocxReader.parseContainerChildBodyChildren` ([line 1291-1322](https://github.com/PsychQuant/ooxml-swift/blob/v0.19.7/Sources/OOXMLSwift/IO/DocxReader.swift#L1291-L1322)) had only `case "p"` / `case "tbl"` / `default: continue` after sub-stack A landed. Body-level `<w:bookmarkStart>` / `<w:bookmarkEnd>` inside `<w:hdr>` / `<w:ftr>` / `<w:footnote>` / `<w:endnote>` were still silently dropped on save — same data-loss class #212 was meant to close, just in a different parser entry point.

The dead-code calibration walker added in sub-stack A (`collectBodyLevelBookmarkIds(header.bodyChildren)` at DocxReader.swift:422-432) was the smoking gun: it iterated structures the parser never populated. A-CONT mirrors the exact same fix shape from `parseBodyChildren` (typed branches for bookmarkStart/bookmarkEnd, explicit skip for sectPr, raw-passthrough default) into the container parser entry point.

#### A-CONT P0 #2 — `Document.getBookmarks()` surfaces body-level `.bookmarkMarker` entries

`Document.getBookmarks()` ([line 2122-2136](https://github.com/PsychQuant/ooxml-swift/blob/v0.19.7/Sources/OOXMLSwift/Models/Document.swift#L2122)) iterated only `case .paragraph` reading `para.bookmarks` — never `case .bookmarkMarker`. Pre-fix the marker was dropped on disk (so listing nothing was at least consistent); post-sub-stack-A the marker survives on disk but was invisible to MCP `list_bookmarks` discovery — silent UX regression where users couldn't see, name, jump-to, or delete preserved TOC anchors via MCP.

A-CONT extends `getBookmarks()` to walk body-level `.bookmarkMarker(BookmarkRangeMarker)` entries. Only `.start` markers carry a name (per OOXML — `.end` markers match by id). `paragraphIndex = -1` sentinel indicates "not inside a paragraph" (the marker sits at body level). Tables / content controls / raw block elements remain out of `getBookmarks()` scope — a separate `getAllBookmarks()` walker covering full container coverage is a follow-up if needed.

#### A-CONT P1 — Matrix-pin extension: container-source parity assertion

`testDocumentContentEqualityInvariant` matrix-pin extended with `assertContainerBookmarkStartParity` helper that enumerates all `word/header*.xml` / `word/footer*.xml` / `word/footnotes.xml` / `word/endnotes.xml` parts in source + output, counts `<w:bookmarkStart>` per part, asserts parity. Catches future parser-asymmetry regressions of the same class.

#### A-CONT P2 — Stale comment fix

`parseBodyChildren`'s pre-fix doc comment ("Other elements are skipped") didn't reflect the v0.19.6 `default:` raw-preserve behavior. Updated to document the actual semantics — `<w:bookmarkStart>` / `<w:bookmarkEnd>` produce typed `BodyChild.bookmarkMarker`, `<w:sectPr>` is skipped, all other elements are captured as `BodyChild.rawBlockElement` ("if not typed, preserve as raw" principle).

### Tests

- 2 new tests in `Tests/OOXMLSwiftTests/Issue58_60ContentPreservationTests.swift`: `testHeaderBodyLevelBookmarkRoundTripPreserved`, `testGetBookmarksSurfacesBodyLevelMarkers`
- `testDocumentContentEqualityInvariant` extended with `assertContainerBookmarkStartParity` call (4 container types)
- Suite total: 658 tests pass / 1 skipped / 0 failures (656 v0.19.6 baseline + 2 A-CONT new tests)

### API additions (v0.19.7, additive — no breaking change vs v0.19.6 contract)

- No new public types or signatures. `getBookmarks()` return shape unchanged; the new `paragraphIndex = -1` sentinel for body-level markers is an additive semantic (callers that don't check the sentinel get the body-level bookmarks alongside paragraph-level ones, which is the intended behavior).

### Spectra change

This release ships sub-stack A-CONT mini-cycle. Re-numbers planned sub-stack B → v0.19.8 + v3.13.8 (sub-stack C unchanged at v0.20.0 + v3.14.0). The convergence-cycle methodology is working as intended: per-task gate caught one parser entry point; 6-AI verify caught the symmetric sibling. Sub-stack A took 2 sub-cycles (A + A-CONT) to drain #212 fully — same shape as R5 → R5-CONT-4 needing 5 sub-cycles to drain #56.

## [0.19.6] - 2026-04-27

### Fixed — PsychQuant/che-word-mcp#58 (sub-stack A of document-content-preservation)

Body-level `<w:bookmarkStart>` / `<w:bookmarkEnd>` (e.g., TOC `_Toc<digits>` anchors that wrap multiple paragraphs) were silently dropped on body-mutating save. `DocxReader.parseBodyChildren` switch only handled `<w:p>` / `<w:tbl>` / `<w:sdt>`; the `default: continue` branch silently dropped any other direct child of `<w:body>`. Reproduced on the document fixture: 1 of 45 bookmarks lost on round-trip (the TOC anchor matching `_Toc\d+`).

#### Architectural change: BodyChild typed + raw catch-all

`BodyChild` enum gains two cases under the unifying principle "**if not typed, preserve as raw**":

```swift
public enum BodyChild: Equatable {
    case paragraph(Paragraph)
    case table(Table)
    case contentControl(ContentControl, children: [BodyChild])
    case bookmarkMarker(BookmarkRangeMarker)        // ← NEW typed
    case rawBlockElement(RawElement)                 // ← NEW generic catch-all
}
```

- `parseBodyChildren` switch gains explicit `case "bookmarkStart"` and `case "bookmarkEnd"` branches producing `BodyChild.bookmarkMarker(BookmarkRangeMarker(...))`.
- The `default:` branch now captures unrecognized elements as `BodyChild.rawBlockElement(RawElement(name:..., xml:...))` — same architectural pattern as `Run.rawElements` (v0.14.0+, #52). Forward-compatible with other EG_BlockLevelElts members (`<w:moveFromRangeStart>`, body-level `<w:commentRangeStart>`, vendor extensions).
- `<w:sectPr>` gets an explicit `case "sectPr": continue` to preserve pre-fix behavior (it's parsed separately into `WordDocument.sectionProperties`, not into `BodyChild`).

#### `BookmarkRangeMarker.name: String?` field

Added `name: String?` (default nil) to `BookmarkRangeMarker` so body-level marker entries can carry the bookmark's name (paragraph-level markers have the name on `Paragraph.bookmarks`, but body-level markers have no enclosing paragraph). Existing initializer call sites unaffected (new param has default).

#### `nextBookmarkId` calibration extension

The `nextBookmarkId` calibration walker now ALSO walks body-level `BookmarkRangeMarker` entries across body / headers / footers / footnotes / endnotes — not just paragraph-level `paragraph.bookmarkMarkers`. This prevents future API-built bookmarks from colliding with existing body-level ids.

#### Cross-cutting matrix-pin (initial version)

New `testDocumentContentEqualityInvariant` (in `Tests/OOXMLSwiftTests/Issue58_60ContentPreservationTests.swift`) asserts content-equality round-trip on the document fixture across preservation classes:

- **Sub-stack A (this version)**: `<w:bookmarkStart>` count parity (catches #212 class). Test passes with 45=45 on document fixture.
- **Sub-stack B (lands with v0.19.7 / #59)**: `<w:t>` total character content parity.
- **Sub-stack C (lands with v0.20.0 / #60)**: `<w:rFonts>` / `<w:noProof>` / `<w:lang>` / `<w:kern>` / `w14:*` count parity.

The pin asserts CONTENT equality (counts and joined-strings), not BYTE equality — Word's own canonicalization (e.g., adjacent run consolidation) is allowed to differ. Same architectural pattern as R5-CONT-4's `testRevisionTypeMatrixAcceptRejectCompleteness` structural-symmetry pin.

### Tests

- 4 new tests in `Tests/OOXMLSwiftTests/Issue58_60ContentPreservationTests.swift`: `testBodyLevelBookmarkRoundTripPreserved`, `testBodyLevelUnknownElementPreservedAsRaw`, `testNextBookmarkIdReflectsBodyLevelBookmarksAfterRead`, `testDocumentContentEqualityInvariant` (initial version)
- Suite total: 656 tests pass / 1 skipped / 0 failures (652 v0.19.5 baseline + 4 v0.19.6 new tests)

### API additions (v0.19.6, additive — no breaking change vs v0.19.5 contract)

- `BodyChild.bookmarkMarker(BookmarkRangeMarker)` — typed body-level bookmark marker
- `BodyChild.rawBlockElement(RawElement)` — generic catch-all for unrecognized direct children of `<w:body>`
- `BookmarkRangeMarker.name: String?` — new optional field; default nil; existing callers unaffected

### Spectra change

This release implements sub-stack A of `che-word-mcp-issue-58-59-60-document-content-preservation` (sub-stack B → v0.19.7 / #59 whitespace overlay; sub-stack C → v0.20.0 / #60 RunProperties audit + final matrix-pin extension).

## [0.19.5] - 2026-04-26

### Fixed — 6 P0 + 5 P1 + R5-CONT 7 P0 + 5 P1 + R5-CONT-2 5 P0 + 4 P1 + R5-CONT-3 1 P0 + 4 P1 + R5-CONT-4 1 P0 + 3 P1 from PsychQuant/che-word-mcp#56 rounds 4 + 5 + 6 + 7 + 8 verify

The R3 stack landed in commits dated 2026-04-26 but the round-4 6-AI verify (Agent Team × 5 + Codex) returned BLOCK with 6 P0 + 7 P1 findings spanning walker asymmetry, sentinel collision, attribute-escape gaps, block-level SDT propagation, container-symmetric `replaceText`, and container `<w:tbl>` capture. The R5 stack closed those (see "R5 stack" sub-block below). The round-5 6-AI verify (https://github.com/PsychQuant/che-word-mcp/issues/56#issuecomment-4321866434) then returned BLOCK with 7 NEW P0 findings rooted in a single structural pattern: R5 P0 #6 promoted `bodyChildren` to canonical container storage with `paragraphs` as a flat backward-compat computed view, but several call sites still iterated `.paragraphs`, silently dropping anything inside container tables / contentControls. The R5-CONTINUATION sub-block (§11) closes those + 5 adjacent P1 findings via the same per-task verify gate discipline, in the same release. v0.19.5 ships both stacks as a single coordinated tag.

### R5-CONTINUATION sub-block — 7 P0 + 5 P1 from R5 verify (round-5 stack-completion)

#### R5-CONT P0 #1 — handleMixedContentWrapperRevision walks container bodyChildren

The four container loops in `Document.handleMixedContentWrapperRevision` were iterating `headers[hi].paragraphs` (flat computed view), missing wrappers inside container tables / SDTs. `transformInBodyChildren` is now parameterized over `partKey` and the four container loops route through it on `bodyChildren`. Body branch unchanged. Closes verify R5 P0 #1 + Logic L2 + DA C1.

#### R5-CONT P0 #2 — DocxReader per-container revision propagation walks bodyChildren

`propagateRevisionsFromBodyChildren` parameterized over `source: RevisionSource = .body`. The four per-container revision propagation loops in `DocxReader.read` collapse to single calls of the helper with the correct source label, walking each container's `bodyChildren` (not `.paragraphs` flat view). Typed Revisions inside container tables / nested tables / contentControls now reach `document.revisions.revisions`. Also closes DA-N H1 (hardcoded `.body` source label).

#### R5-CONT P0 #3 — replaceText(.all) recurses into container bodyChildren

The four container loops in `Document.replaceText(scope: .all)` now route through the existing `replaceTextInBodyChildren` recursion, walking `bodyChildren` (incl. tables, nested tables, contentControl). Local-var copy pattern (`var children = container.bodyChildren` → mutate → write back) avoids Swift exclusivity violations from `mutating self` recursive calls. Closes verify R5 P0 #3 + Codex P1 + Regression F1 + DA C1.

#### R5-CONT P0 #4 — partKey unification between DocumentWalker and Header/Footer.fileName

`DocumentWalker.headerPartKey(for:)` and `footerPartKey(for:)` now delegate to `header.fileName` / `footer.fileName` — the same accessor `DocxWriter` uses for dirty-gate checks. Pre-fix the walker's private `defaultHeaderFileName` switch (returned `header2.xml` for `.even`) disagreed with the model's `headerEven.xml` for every (HeaderFooterType, originalFileName=nil) combination, producing silent loss-on-save for API-built containers. Closes verify R5 P0 #4 + Logic L1.

#### R5-CONT P0 #5 — acceptRevision typed .deletion routes by revision.source

New `sourceToPartKey(_ source: RevisionSource) -> String` and `applyToParagraph(at:in:mutate:) -> String?` helpers. The typed `.deletion` branch now consults `revision.source` to find the right paragraph slot (across body, headers, footers, footnotes, endnotes — incl. nested tables / contentControl). Throws `RevisionError.notFound` on miss instead of silent no-op. `modifiedParts` marked with the actual mutated part. Closes verify R5 P0 #5 + DA C2 (silent corruption: container .deletion silently no-op'd OR deleted the wrong body paragraph) + DA H2 (block-level SDT internal .deletion).

#### R5-CONT P0 #6 — toXMLSortedByPosition filters API-built runs/hyperlinks symmetric with contentControls

The four positioned-list builder loops for runs / hyperlinks / fieldSimples / alternateContents now apply the `where position > 0` filter (matching what contentControls already had). The `position == 0` API-built entries emit in the legacy post-content section so they land at end-of-paragraph rather than sorting BEFORE source-loaded children. Closes verify R5 P0 #6 + DA C3 (asymmetric sentinel handling: source-loaded paragraph + `insertText` previously placed text at paragraph head).

#### R5-CONT P0 #7 — getHyperlinks walks all parts

Public `Document.getHyperlinks()` routes through `DocumentWalker.walkAllParagraphs(in: self)` so the returned id/text/url/anchor/type tuple list covers every part (incl. tables / SDT children inside body / headers / footers / footnotes / endnotes). Pre-fix only body top-level paragraphs were listed → the listed-id set was a strict subset of what `updateHyperlink` / `deleteHyperlink` could find. Closes verify R5 P0 #7 + DA C5.

### R5-CONTINUATION P1 follow-ups

- **R5-CONT P1 #8** — `updateHyperlink(url:)` URL sync targets the OWNING part's rels file (`word/_rels/header*.xml.rels`, `footer*.xml.rels`, `footnotes.xml.rels`, `endnotes.xml.rels`) instead of always document-scope. New per-container `relationships: RelationshipsCollection` fields on `Header` / `Footer` / `FootnotesCollection` / `EndnotesCollection`. `Relationship` now Equatable with mutable `target` + optional `targetMode`. New `parseRelationshipsFile(at:)` generic parser; new `writeRelationshipsCollection(_:to:)` writer helper. Codex caught a per-part rId scoping edge case during scoped verify: the merged-rels lookup must search container rels FIRST so colliding ids resolve against the correct part — fixed via `mergedRels = containerRels + documentRels` order with a dedicated regression test. Closes verify R5 P1 #8 + Logic L4 + Codex P1 #4.
- **R5-CONT P1 #9** — Container `toXML()` for Header/Footer/Footnote/Endnote routes through `DocxWriter.xmlForBodyChild` (promoted from private to internal). The `.contentControl` arm now emits `<w:sdt>...</w:sdt>` instead of being silently dropped. Closes verify R5 P1 #9 + Logic L6 + Codex P2.
- **R5-CONT P1 #10** — XML escape sweep audit table tightened to reflect byte-equivalence reality. Investigation found all 20+ remaining local `escapeXML(_:)` helpers across `Hyperlink.swift`, `Footer.swift`, `Comment.swift`, `Image.swift`, `Revision.swift`, and the 10 `Field.swift` instances escape ALL FIVE attribute-significant chars (`& < > " '`) — the prior R3-stack note that "only `'` is missed" was stale. DocxWriter's `escapeAttr` is intentional 4-char (single-quote allowed unescaped inside double-quoted attributes per XML spec). True consolidation onto a single helper is a code-hygiene follow-up; no security impact remains. Closes verify R5 P1 #10 + DA H3.
- **R5-CONT P1 #11** — Roundtrip variant added for `testBlockLevelSDTWrappedRevisionAcceptPersistsThroughRoundtrip` (the highest-risk in-memory mutation test DA H5 explicitly called out). Pure-emit and API-throw tests intentionally remain in-memory because the writer-side check is on the toXML/parser path itself; adding mechanical variants would not catch additional regressions per category. Closes verify R5 P1 #11 + DA H5.
- **R5-CONT P1 #12** — `DocxReader.walkAllParagraphs` private duplicate removed. `nextBookmarkId` calibration now routes through the shared `DocumentWalker.walkAllParagraphs`. Remaining `for header in document.headers` loops in production code are intentional (DocumentWalker primitive itself + per-container revision propagation that needs per-iteration source labels). Closes verify R5 P2 #13 + DA C4 (the "single walker = no walker asymmetry" promise).

### Tests — R5-CONTINUATION

- 11 new tests in `Tests/OOXMLSwiftTests/Issue56R4StackTests.swift` (one per P0 + P1 finding, plus the Codex-caught rId collision regression and the §11.11 SDT-revision roundtrip variant)
- 1 pre-existing test (testUpdateHyperlinkInsideHeaderTableSucceeds, §8.3) updated to use the new `header.relationships` field instead of the pre-R5-CONT `document.hyperlinkReferences` workaround
- Suite total: 640 tests pass / 1 skipped / 0 failures (628 R5 baseline + 12 R5-CONTINUATION new tests)

### API additions (R5-CONTINUATION, additive — no breaking change vs. R5 stack contract)

- `Header.relationships`, `Footer.relationships`, `FootnotesCollection.relationships`, `EndnotesCollection.relationships` — new `var relationships: RelationshipsCollection` fields for per-container rels storage. Empty for API-built containers; populated by DocxReader; emitted by DocxWriter when non-empty.
- `Relationship` now `Equatable`. `target` is mutable; new optional `targetMode: String?` for hyperlink rels (`TargetMode="External"` round-trip).
- `RelationshipsCollection` now `Equatable`.
- `DocxReader.parseRelationshipsFile(at:)` — new internal generic per-file rels parser used for per-container rels.
- `DocxWriter.xmlForBodyChild(_:)` — promoted from `private static` to `internal static` so container `toXML()` can reuse the SDT serialization.

### R5-CONT-2 sub-block — 5 P0 + 4 P1 from R5-CONT 6-AI verify (round-6 cross-cutting completion)

The R5-CONT 6-AI verify (https://github.com/PsychQuant/che-word-mcp/issues/56#issuecomment-4322314964) returned BLOCK with 5 NEW P0 silent-corruption surfaces. Per-task gates closed each NARROW R5 verify finding but missed cross-fix asymmetries: accept↔reject mirror, update↔delete mirror, partial filter coverage, and cross-helper invariants (writer's `paragraphIndex` semantic vs lookup helper's flat-counter semantic). R5-CONT-2 closes the 5 P0 + 4 of 5 P1 (1 P1 deferred — see Caveats below) via the same per-task gate.

#### R5-CONT-2 P0 #1 + #5 — paragraphIndex per-paragraph counter

`propagateRevisionsFromBodyChildren` previously took an external `paragraphIndex` parameter. Container call sites passed `0` for ALL revisions; body case `.contentControl` passed body-children enum index. Both diverged from `applyToParagraph`'s flat-paragraph counter lookup. Fix: helper now uses an internal `var counter = 0` that increments per visited paragraph (recursing into tables / nested tables / SDT inner). Body propagation collapses to a single helper call (the per-case body switch is removed). Container call sites drop the `paragraphIndex: 0` argument. Single source of truth for paragraph-position semantics.

#### R5-CONT-2 P0 #2 — `deleteHyperlink` targets owning part rels

`Document.deleteHyperlink` only updated `document.hyperlinkReferences` and unconditionally marked `word/_rels/document.xml.rels` dirty. Container hyperlinks deleted left orphan rels in `header*.xml.rels` AND wrongly dirtied document rels. Mirror of R5-CONT P1 #8 `updateHyperlink(url:)` fix — new `removeHyperlinkRelTarget(rId:partKey:)` routes via the owning part's relationships; correct rels file marked dirty.

#### R5-CONT-2 P0 #3 — `rejectRevision` typed `.insertion` routes by `revision.source`

`rejectRevision`'s typed `.insertion` branch was body-only — same class as the R5-CONT P0 #5 `acceptRevision` typed `.deletion` bug, but for the reject side and never mirrored. A container-source `.insertion` rejected via `rejectRevision` would silently no-op OR (worse) DELETE BODY TEXT matching `newText` substring. Fix: typed `.insertion` now routes by `revision.source` via the same `applyToParagraph` + `sourceToPartKey` helpers `acceptRevision` already uses. Throws `RevisionError.notFound` on miss instead of silent corruption.

#### R5-CONT-2 P0 #4 — `toXMLSortedByPosition` filter sweep covers all 12 positioned collections

R5-CONT P0 #6 added the `where position > 0` filter to runs / hyperlinks / fieldSimples / alternateContents (4 of 12 positioned collections). The 8 remaining (`bookmarkMarkers`, `commentRangeMarkers`, `permissionRangeMarkers`, `proofErrorMarkers`, `smartTags`, `customXmlBlocks`, `bidiOverrides`, `unrecognizedChildren`) still went into the sort list unconditionally → API-built marker (constructed with explicit `position == 0`) sorted BEFORE every source-loaded child and landed at paragraph head. Fix: filter applied to all 8 remaining collections; symmetric post-content emit added for the position-0 entries.

### R5-CONT-2 P1 follow-ups

- **R5-CONT-2 P1 #6** — `Relationship.rawType: String` preserves the literal source `Type` attribute string. `parseRelationshipsFile` populates it from the source attribute regardless of typed-enum recognition. `writeRelationshipsCollection` prefers `rel.rawType` over `rel.type.rawValue`. Unknown vendor extension types (VML / OLE / Word extension rels) round-trip byte-equivalent instead of being downgraded to `Type=""` (which is invalid OOXML rels).
- **R5-CONT-2 P1 #7** — Hyperlink rels lookup in `parseHyperlink` adds `&& $0.type == .hyperlink` filter to `first(where:)`. Pre-fix the id-only match could resolve a header hyperlink's rId1 to a document-scope rels entry of type `header` (Type=header Target=header1.xml) — wrong-type silent resolution to a part path string. Fix combines with R5-CONT P1 #8's container-first merge order to fully close the cross-part rId resolution surface.
- **R5-CONT-2 P1 #8** — Hyperlink id format includes part scope. Body hyperlinks keep `<rId-or-anchor-or-hl>@<position>`; container hyperlinks (header / footer / footnote / endnote) get prepended with the container part fileName (e.g., `header1.xml:rId1@0`). New `rewriteHyperlinkIdsInBodyChildren` post-processes parsed container bodyChildren to part-scope every hyperlink id (idempotent; only prefixes ids that don't already contain `:`). After R5-CONT P0 #7 made `getHyperlinks` cross-part, two parts producing same `rId@position` were indistinguishable to MCP callers — now disambiguated.
- **R5-CONT-2 P1 #10** — Stale rels file removal. `writeHeader` / `writeFooter` / `writeFootnotes` / `writeEndnotes` add `else if FileManager.default.fileExists(atPath: relsURL.path) { try? FileManager.default.removeItem(at: relsURL) }` so emptying a container's relationships collection (e.g., via `Document.deleteHyperlink`) actually removes the stale `word/_rels/<container>.xml.rels` file from disk on save. Pre-fix overlay-mode preserved the stale file — Word and validators warn about unused relationships.

### Caveats — R5-CONT-2 P1 #9 deferred

R5-CONT verify DA C5 flagged a fileName-collision risk for two API-built `.default` headers without `originalFileName` set (both produce `header1.xml`, leading to `updateHyperlinkRelTarget` partKey-loop matching both). Investigation showed:

1. The public `Document.addHeader(text:type:)` API already routes through `allocateHeaderFileName(for:)` which auto-suffixes — collision only arises when callers SKIP this API and directly construct `Header(id:type:)` then append to `document.headers` raw.
2. A complete fix requires either auto-allocation in `Header` init referencing parent Document state (invasive — Header doesn't know its parent), OR writer-side collision detection + rename (introduces in-memory != on-disk non-determinism).

R5-CONT-2 documents the limitation: callers building multiple same-type containers SHALL use the public `addHeader` / `addFooter` API rather than direct construction. A follow-up issue is tracked for full auto-allocation.

### Tests — R5-CONT-2 stack

- 5 new tests in `Tests/OOXMLSwiftTests/Issue56R4StackTests.swift` (one per P0 #1+#5, P0 #2, P0 #3, P0 #4 — the P1s are validated by the per-fix Codex scoped review and the running suite)
- 1 pre-existing test (`testUpdateHyperlinkUrlInsideHeaderTargetsHeaderRels` §11.8) updated to use `id.contains("rId99")` instead of `id.hasPrefix("rId99")` to accommodate the new container-id format
- Suite total: 645 tests pass / 1 skipped / 0 failures (640 R5-CONT baseline + 5 R5-CONT-2 new tests)

### API additions (R5-CONT-2, additive — no breaking change vs. R5-CONT contract)

- `Relationship.rawType: String` (new field with default = `type.rawValue`); `Relationship.init(...)` gains optional `rawType: String? = nil` parameter
- Container hyperlink id format change is technically observable but follows the same backward-compat path as the R3-stack `<rId>@<position>` change: callers who cached pre-R5-CONT-2 ids and look them up after upgrade will get nil; mitigation is to re-parse documents

### R5-CONT-3 sub-block — 1 P0 + 4 P1 + matrix-completeness pin from R5-CONT-2 6-AI verify (round-7 cycle convergence)

The R5-CONT-2 6-AI verify (https://github.com/PsychQuant/che-word-mcp/issues/56#issuecomment-4322505227) returned BLOCK with 1 P0 + 4 P1 from devil's advocate (other 4 reviewers PASS). The P0: `rejectRevision` typed `.deletion` was a silent no-op at the file level — comment claimed "just clear the marker" but ONLY removed `document.revisions[id]`. `paragraph.revisions` still contained the Revision id; `run.revisionId` still referenced it; `Paragraph.toXML()` still wrapped the runs in `<w:del>` on save. Same class as the R5/R5-CONT/R5-CONT-2 cycle's repeated finding: per-task gate covered SPECIFIC cases (insertion accept/reject mirror) but missed SYMMETRIC siblings (the rest of the typed Revision matrix). R5-CONT-3 closes the P0 + 4 P1 + adds an explicit cross-cutting symmetry test pin to break the convergence cycle.

#### R5-CONT-3 P0 #1 + P1 #2 — `rejectRevision` typed cases clear paragraph + run revision state

`rejectRevision` typed `.deletion` branch (and `.formatting` / `.paragraphChange` / `.formatChange` / `.moveFrom` / `.moveTo`) now route through `applyToParagraph(in: revision.source)` with a `clearMarker` closure that:
- removes the typed Revision from `paragraph.revisions[id]`
- clears `run.revisionId` for any matching run
- clears `paragraph.paragraphFormatChangeRevisionId` (for pPrChange)
- clears `run.formatChangeRevisionId` (for rPrChange)

§15.6's matrix test caught a related gap on first run: §13.3's `rejectRevision` typed `.insertion` (R5-CONT-2) only ran `removeText` but didn't clear paragraph/run state. Same closure pattern extended there (`removeAndClear` replaces the prior `removeText`-only closure).

#### R5-CONT-3 P1 #3 — `sourceToPartKey` throws on orphan container source

Pre-fix the helper silently fell back to `"word/document.xml"` when source `.header(id:X)` / `.footer(id:X)` named a non-existent container. Wrong-part dirty masked orphan-revision logic bugs. Now: throws `RevisionError.notFound(revisionId)`. Signature changes from `(_ source: RevisionSource) -> String` to `(_ source: RevisionSource, revisionId: Int) throws -> String`. All 3 call sites updated with `try` + revisionId argument.

#### R5-CONT-3 P1 #4 — `deleteHyperlink` sweeps legacy doc-scope rels

`removeHyperlinkRelTarget` now defensively sweeps `document.hyperlinkReferences` for the rId when partKey is non-body. R5-CONT P1 #8 introduced per-container rels but documents migrated from the older single-rels model could still carry the same rId in document-scope (legitimate when caller historically used document-scope before the migration). Without this sweep, container deletes leave a doc-scope orphan that never cleans up.

#### R5-CONT-3 P1 #5 — public collision detection + repair for multi-instance same-type containers

R5-CONT-2 §13.8 deferred this — the auto-allocation in `Header` init referencing parent Document state was invasive (Header doesn't know its parent), and writer-side rename introduced in-memory != on-disk non-determinism. R5-CONT-3 closes the deferral with a public diagnostic + opt-in repair helper:

- `Document.containerFileNameCollisions: [(scope: String, fileName: String, indices: [Int])]` — empty when clean, surfaces all collisions for MCP / diagnostic tools to warn before save
- `Document.repairContainerFileNames()` — auto-reassigns `originalFileName` on the SECOND+ instances using the same `allocateHeaderFileName` / `allocateFooterFileName` helper the public `addHeader` / `addFooter` API uses; first instance keeps its existing fileName; marks every reassigned container's part dirty; idempotent

Caller pattern: call `repairContainerFileNames()` just before save when constructing containers via direct `headers.append(...)` rather than `addHeader`. The public API path (addHeader/addFooter) auto-handles, so the helper is only needed for direct-construction flows.

#### R5-CONT-3 cross-cutting symmetry pin — revision type matrix completeness

`testRevisionTypeMatrixAcceptRejectCompleteness` exercises 14 cases (7 typed Revision types × accept + reject). Each case asserts: (1) operation succeeds or throws documented error; (2) `document.revisions` cleared; (3) `paragraph.revisions` cleared (file-state convergence); (4) no silent partial state on revision-id refs. This pin closes the convergence cycle: per-task gate alone discovers SPECIFIC bugs; matrix-pin catches SYMMETRIC siblings before the next 6-AI verify round flags them.

### Tests — R5-CONT-3 stack

- 5 new tests in `Tests/OOXMLSwiftTests/Issue56R4StackTests.swift` (one per §15.1+§15.2 / §15.3 / §15.4 / §15.5 / §15.6)
- Suite total: 650 tests pass / 1 skipped / 0 failures (645 R5-CONT-2 baseline + 5 R5-CONT-3 new)

### API additions (R5-CONT-3, additive — no breaking change vs. R5-CONT-2 contract)

- `Document.containerFileNameCollisions: [(scope: String, fileName: String, indices: [Int])]` — public diagnostic
- `Document.repairContainerFileNames()` — public mutator (idempotent)
- `sourceToPartKey` is private — internal change, no API impact

### R5-CONT-4 sub-block — 1 P0 + 3 P1 from R5-CONT-3 6-AI verify (round-8 acceptRevision symmetry + matrix-pin tightening)

The R5-CONT-3 6-AI verify (https://github.com/PsychQuant/che-word-mcp/issues/56#issuecomment-4322571860 + Codex confirmation 4322576289) returned BLOCK with 1 P0 + 4 P1. The P0: `acceptRevision` typed cases (`.insertion` / `.deletion` / `.formatting` / `.paragraphChange` / `.formatChange` / `.moveFrom` / `.moveTo`) all left paragraph/run revision markers in place — `paragraph.revisions[id]` / `run.revisionId` / `run.formatChangeRevisionId` / `paragraphFormatChangeRevisionId` were never cleared, so `Paragraph.toXML()` re-emitted `<w:ins>` / `<w:del>` / `<w:rPrChange>` / `<w:pPrChange>` wrappers on save. API state said "accepted" but file persistence still had the wrapper. Same class as R5-CONT-2 P0 #1 + R5-CONT-3 P0 #1 — but on the ACCEPT side and across ALL 7 typed branches. R5-CONT-3's §15.6 matrix-pin had an `if operation == "reject"` guard that documented the bug as expected behavior. R5-CONT-4 closes the P0 by mirroring R5-CONT-3's clearMarker pattern onto the accept side, removes the asymmetry guard so the matrix-pin asserts both sides, and replaces a ternary `XCTAssertNil` anti-pattern that false-passed on regression. §17.4 closes the related Logic HIGH `repairContainerFileNames` rels-dirty-marking gap.

#### R5-CONT-4 P0 #1 — `acceptRevision` typed cases clear paragraph + run revision state

`acceptRevision` typed branches now route through `applyToParagraph(in: revision.source, mutate: clearAllMarkers)` with a `clearAllMarkers` closure that:
- removes the typed Revision id from `paragraph.revisions`
- clears `run.revisionId` for any matching run
- clears `paragraph.paragraphFormatChangeRevisionId` (for pPrChange)
- clears `run.formatChangeRevisionId` (for rPrChange)

Mirror of R5-CONT-3 P0 #1 + P1 #2's reject-side fix, applied to all 7 accept-side typed branches. `.deletion` keeps the `removeText` behavior AND adds `clearAllMarkers`. Throws `RevisionError.notFound` on miss instead of silent no-op. `modifiedParts` marked with the actual mutated part. Closes verify R5-CONT-3 P0 #1 + DA R6-NEW-1 (4 adversarial tests DA added all failed pre-fix: `.insertion` → `<w:ins>` remains; `.deletion` → `<w:del>` remains with empty `<w:delText>` — worse corruption; `.formatChange` → `<w:rPrChange>` remains; `.paragraphChange` → `<w:pPrChange>` remains).

#### R5-CONT-4 P1 #2 — Matrix-pin asserts both accept AND reject — removes asymmetry guard

R5-CONT-3's `testRevisionTypeMatrixAcceptRejectCompleteness` had `if operation == "reject"` guarding the paragraph-state cleanup assertions, with comment "consistent with their CURRENT contracts". R5-CONT-3 verify proved that documented "current contract" WAS the bug: the guard hid the §17.1 P0. R5-CONT-4 removes the guard. Both accept and reject SHALL satisfy the same paragraph-state cleanup invariants. The matrix now exercises 14 cases (7 typed Revision types × accept + reject) and asserts file-state convergence on EVERY case. Closes verify R5-CONT-3 P1 §15.6.

#### R5-CONT-4 P1 #3 — Replace ternary `XCTAssertNil` anti-pattern with `XCTAssertNotEqual`

The matrix-pin had `XCTAssertNil(<bool> ? 1000 : nil)` — if a regression set `revisionId = 2000` instead of nil, the ternary would still evaluate to nil (because the `<bool>` would be false) and the assertion would PASS, silently masking the bug. Replaced with `XCTAssertNotEqual(value, 1000)`, which fails for both nil-but-wrong-value AND non-cleared-marker regressions. Closes verify R5-CONT-3 P1 §15.6 / DA R6-NEW-3 / Logic L7.

#### R5-CONT-4 §17.4 — `repairContainerFileNames` marks document rels + content-types dirty

Pre-fix `repairContainerFileNames` reassigned `originalFileName` and marked the renamed container's part dirty (e.g., `word/header2.xml`), but `word/_rels/document.xml.rels` still referenced the OLD path (`header1.xml`) and `[Content_Types].xml` still listed it. `hasNewTypedRelationships` returned false (header IDs unchanged) so the writer's overlay-mode skipped re-emitting `document.xml.rels`. After save, rels pointed to `header1.xml` but the actual file lived at `header2.xml` — Word couldn't open the result. Fix: introduces a `renamed` flag; when ANY rename occurs, marks BOTH `word/_rels/document.xml.rels` AND `[Content_Types].xml` dirty so the writer's overlay-mode re-emits both with the new container fileName references. New test `testRepairContainerFileNamesDirtiesDocumentRels` verifies the dirty-set membership. Closes verify R5-CONT-3 Logic HIGH §15.4.

### Tests — R5-CONT-4 stack

- 2 new tests in `Tests/OOXMLSwiftTests/Issue56R4StackTests.swift` (one per §17.1 P0 + §17.4 Logic HIGH); §17.2 + §17.3 tighten the existing matrix-pin from §15.6
- Suite total: 652 tests pass / 1 skipped / 0 failures (650 R5-CONT-3 baseline + 2 R5-CONT-4 new)

### Caveats — R5-CONT-4

- **§15.5 deferred (contested finding)**: R5-CONT-3 verify Logic HIGH flagged `removeHyperlinkRelTarget`'s legacy doc-scope sweep as over-aggressive (could delete legitimate body rels when a header rel uses the same rId). Codex independently assessed §15.5 as appropriate for its narrow scope (sweep only fires for non-body partKey, the colliding-rId-as-legitimate-body-rel scenario requires migrated docs that already had rId scope ambiguity). Deferred pending agreement; the contested finding is documented here so consumers know the conservative behavior is per-design under at least one reviewer's interpretation.

### API additions (R5-CONT-4, additive — no breaking change vs. R5-CONT-3 contract)

- No new public API. R5-CONT-4 is internal (acceptRevision branches) + test-tightening (matrix-pin) + writer dirty-set repair (`repairContainerFileNames`).

### R5 stack — original 6 P0 + 5 P1 (preserved verbatim from initial v0.19.5 draft)

#### R5 P0 #1 — Mixed-content revision wrapper walker SHALL find wrappers in every part

`Document.handleMixedContentWrapperRevision` no longer body-only. New `DocumentWalker.walkAllParagraphs(in:visit:)` enumerates every paragraph across body (recursing into tables / nested tables / contentControl children), each header (`word/header*.xml`), each footer (`word/footer*.xml`), each footnote, and each endnote — with the originating part key passed to the visit callback. Helper now returns `(paragraph, indexInParagraph, partKey)` and throws `RevisionError.notFound(id)` on miss instead of silent return; caller updates `modifiedParts.insert(partKey)` (not blanket `word/document.xml`) on success and propagates the throw on miss. `acceptRevision` / `rejectRevision` / `acceptAllRevisions` / `rejectAllRevisions` now correctly handle wrappers in headers, footers, footnotes, and endnotes.

#### R5 P0 #2 — Reader assigns source-paragraph child positions starting at 1

`DocxReader.parseParagraph` now initializes `var childPosition = 1` (was 0). `Paragraph.toXMLSortedByPosition` includes ALL contentControls in the positioned-emit list (drops the `> 0` filter); legacy emit path includes only `contentControls.filter { $0.position == 0 }` (the API-built sentinel). `Paragraph.hasSourcePositionedChildren` keeps the `> 0` check (semantics now consistent with positions starting at 1). Eliminates the `position == 0` sentinel collision where a first-child source SDT round-tripped at the same logical position as an API-built one.

#### R5 P0 #3 — Single shared `escapeXMLAttribute` helper across all attribute emit sites

New `internal func escapeXMLAttribute(_:)` in `Sources/OOXMLSwift/IO/XMLAttributeEscape.swift` mapping `& < > " '` → `&amp; &lt; &gt; &quot; &apos;` (Decision 4: `&apos;` not `&#39;` for byte-equivalence with Word). Sweep deletes the 15+ fileprivate duplicates across `Run.swift`, `Revision.swift`, `Paragraph.swift`, `Style.swift`, `Numbering.swift`, `Table.swift`, `Field.swift`, `MathComponent.swift`, `Image.swift`, `Section.swift`, `Comment.swift`, `DocxWriter.swift`. R3-NEW-6's `&#39;` is upgraded to `&apos;` for byte-equivalence. Audit table comment in `Issue56R4StackTests.swift` migrates from R3's deny-list ("all sites covered") to an explicit allow-list naming every emit site that bypasses the helper with rationale (numeric interpolations, pre-validated rIds, verbatim XML, named site-specific exemptions, alternate escape helpers).

#### R5 P0 #4 — Block-level SDT typed Revisions propagate into `document.revisions.revisions`

`DocxReader.read` post-process loop's `case .contentControl` branch now recurses into `contentControl.children` via new `propagateRevisionsFromBodyChildren(_:paragraphIndex:into:)`, propagating any typed `Revision` (with `isMixedContentWrapper`) into `document.revisions.revisions`. Pre-fix `<w:sdt><w:sdtContent><w:p><w:ins w:id="N">...</w:ins></w:p></w:sdtContent></w:sdt>` parsed the typed Revision onto the inner paragraph but the document-level revisions list never saw it — `acceptRevision(id: N)` threw notFound.

#### R5 P0 #5 — `Document.replaceText` symmetric across body and container parts

Headers / footers / footnotes / endnotes branches in `replaceText` (`Document.swift:429-485`) now route through `replaceInParagraphSurfaces(_:find:with:options:)` — the same helper the body path uses. Pre-fix the container loops walked only `para.runs`, silently dropping edits to text inside hyperlinks, fieldSimples, and alternateContents living in headers/footers/footnotes/endnotes. P0 #5's commit also bundled R5 P1 #2 (Footnote.toXML / Endnote.toXML emit from `paragraphs` when populated) because the test path needed both fixes to GREEN.

#### R5 P0 #6 — Container parser captures `<w:tbl>` direct children of header / footer / footnote / endnote roots

`Header`, `Footer`, `Footnote`, `Endnote` gain `public var bodyChildren: [BodyChild] = []` as canonical storage. `paragraphs: [Paragraph]` is now a backward-compatible computed view (get + set; setter preserves table / contentControl positions). `DocxReader.parseContainerBody` and `parseContainerChildBodyChildren` capture both `<w:p>` and `<w:tbl>` direct children. Container `toXML()` emits from `bodyChildren` (Footnote / Endnote keep the legacy single-text-run fallback for API-built notes). `DocumentWalker.walkAllParagraphs` and `DocxReader.walkAllParagraphs` recurse into container `bodyChildren` so paragraphs nested inside container tables (and nested tables) are visible to all walker callers (calibration, mixed-content revision wrapper search, hyperlink ops). `DocxWriter.writeFooter` empty-body sentinel switches from `paragraphs.isEmpty` (would fire for table-only footers) to `bodyChildren.isEmpty`.

### Fixed — P1 follow-ups

- **R5 P1 #1** — `Hyperlink.toXML()` mutation detection upgrades from joined-text comparison to deep `[Run]` equality (`runs == childrenRuns` where `childrenRuns` is `compactMap` of `.run(_)` cases out of `children`). Synthesized `Run.Equatable` covers text + properties via `RunProperties.Equatable`. Closes property-only mutations (e.g., `runs[0].properties.bold = true` with same text) and equal-length text swaps that pre-fix silently dropped on save. Trade-off preserved (non-run order may be lost on hyperlinks containing non-run children, by design).
- **R5 P1 #2** — `Footnote.toXML` and `Endnote.toXML` emit from `bodyChildren` when populated (P0 #5 commit + §6 + §7 cover this). Legacy single-text-run template only fires for API-built notes constructed via the `Footnote(id:text:paragraphIndex:)` initializer without further mutation. A dedicated regression test (`testFootnoteMultiParagraphMutationSurvivesRoundtrip`) pins the contract.
- **R5 P1 #3** — `Document.updateHyperlink` and `Document.deleteHyperlink` walk every part instead of only `body.children[i].paragraph`. New `applyToHyperlink(id:apply:) -> String?` and `removeHyperlink(id:captureRelationshipId:) -> String?` helpers visit body (incl. nested tables / SDT children), headers via `header.bodyChildren`, footers via `footer.bodyChildren`, footnotes, endnotes. `modifiedParts` now picks up the actual owning part. Static dispatch + `Self.` recursion avoids Swift exclusivity errors that arise from `mutating self` recursive calls through `inout` bindings. Fixes the silent "Hyperlink ... not found" mode for any hyperlink living anywhere other than direct body paragraphs.
- **R5 P1 #4** — `SDTParser.parseSDT` recursive call inside `<w:sdtContent>` now passes a positive sibling-counter starting at 1. Nested SDTs receive distinct positions matching their source-document order — no longer collide with the API-built `position == 0` sentinel. Closes DA-N8 (also added a sibling test pinning the one-based counter contract).
- **R5 P1 #5** — Additive `tryAcceptAllRevisions() throws` / `tryRejectAllRevisions() throws` surface aggregate failure as `RevisionError.partialFailure([Int])` listing failing revision ids. Successful sibling revisions are still applied (partial-success semantics). Legacy non-throwing `acceptAllRevisions()` / `rejectAllRevisions()` preserved (delegating via `try?`) so che-word-mcp `Server.swift` compiles unchanged per the R5 design's zero-MCP-source-change discipline.

### Tests — R5 stack

- 14 new tests in `Tests/OOXMLSwiftTests/Issue56R4StackTests.swift` (one per P0 + P1 finding, plus a Codex-added sibling-counter test for §8.4)
- 11 roundtrip variants in `Tests/OOXMLSwiftTests/Issue56R3StackTests.swift` exercising the full DocxWriter→DocxReader cycle on every R3 stack assertion (closes DA-N5 — the all-in-memory R3 pattern was the proven blind spot of R2→R3→R4)
- New helpers: `Helpers/RoundtripHelper.swift` (`roundtrip(_:)`), `Sources/OOXMLSwift/IO/DocumentWalker.swift` (centralized walker abstraction)
- Suite total: 628 tests pass / 1 skipped / 0 failures (582 v0.19.3 baseline + 12 R3 + 14 R4 + 11 roundtrip variants + 9 helper / walker / escape tests)
- Per-task verify gate: scoped Codex CLI run after every P0 / P1 fix; flagged additions fixed inline before commit (e.g., §4 sweep additions for `MathAccent`, `Image`, `Section`, `Comment`)

### API additions (R5 stack, additive — no breaking change vs. v0.19.4 contract)

- `Header.bodyChildren: [BodyChild]`, `Footer.bodyChildren: [BodyChild]`, `Footnote.bodyChildren: [BodyChild]`, `Endnote.bodyChildren: [BodyChild]` — canonical storage promoted from the prior `paragraphs` field. Existing `paragraphs` accessors are now backward-compatible computed views (get + set).
- `RevisionError.partialFailure([Int])` — new error case raised by `tryAcceptAllRevisions` / `tryRejectAllRevisions`.
- `Document.tryAcceptAllRevisions() throws` / `Document.tryRejectAllRevisions() throws` — new throwing variants of the legacy non-throwing accept-all / reject-all methods.
- `internal func escapeXMLAttribute(_:)` (file `XMLAttributeEscape.swift`) — single shared XML attribute escape helper.
- `internal enum DocumentWalker` (file `DocumentWalker.swift`) — `walkAllParagraphs(in:visit:)` and `findUnrecognizedChild(in:name:idMarker:)` cross-part walker.

## [0.19.4] - 2026-04-26 (rolled into v0.19.5; never tagged — see "Skipped versions" above)

### Fixed — 6 P0 + 2 P1 from PsychQuant/che-word-mcp#56 round 3 verify

The v3.13.3 release shipped on top of v0.19.3 and went through a third 6-AI cross-verification round (https://github.com/PsychQuant/che-word-mcp/issues/56#issuecomment-4321007538). Five of six reviewers (logic / regression / security / codex / devil's advocate) returned BLOCK — the R2 fixes themselves introduced 6 new P0 regressions in 4 of 4 batches (anti-pattern: "fixes that save absence but break preserve-order / sync mutation paths"). v0.19.4 closes those 6 P0 plus 2 P1 follow-ups via the spectra change `che-word-mcp-issue-56-r3-stack-completion`. Each fix shipped as an independent commit with its own failing-test → fix → scoped Codex verify gate, breaking the bundle-and-regress cycle.

#### R3-NEW-1 — Hyperlink mutation API round-trips on source-loaded hyperlinks

`Hyperlink.toXML()` now compares `children`-derived run text against `runs` text. Equal → walk `children` (preserves R2 P0-3 source-order between runs and non-run children). Different → walk `runs` (R3-NEW-1: edits via `replaceText` / `updateHyperlink` / `text` setter become visible). Pre-fix v0.19.3 always preferred `children` so source-loaded hyperlink edits silently no-op'd on save.

#### R3-NEW-2 — Paragraph-level `<w:sdt>` round-trips at source position

New `ContentControl.position: Int = 0` field. `DocxReader.parseParagraph` passes `childPosition` to `SDTParser.parseSDT`. `Paragraph.toXMLSortedByPosition` adds contentControls with `position > 0` to the sorted positioned-entry list; legacy post-content emit only fires for `position == 0` (API-built). `hasSourcePositionedChildren` includes `contentControls.position > 0` so SDT-only paragraphs route to sort path. Pre-fix `<w:r>A</w:r><w:sdt>X</w:sdt><w:r>B</w:r>` round-tripped as A → B → SDT.

#### R3-NEW-3 — `insertComment` emits anchor markers on source paragraphs with existing comments

Per-id gate replaces blanket `if commentRangeMarkers.isEmpty` in `Paragraph.toXMLSortedByPosition`. Computes `Set(commentRangeMarkers.map { $0.id })` once; emits `<w:commentRangeStart>` / `<w:commentRangeEnd>` / `<w:commentReference>` for commentIds NOT covered by a source marker. Pre-fix the blanket gate skipped the entire legacy emit when source had any commentRangeMarker → new commentIds via `insertComment` lost ALL their anchor output (comment side-bar showed comment but no scope highlight).

#### R3-NEW-4 — Mixed-content revision wrappers populate both raw and typed representations + accept/reject support

`Revision` gains `isMixedContentWrapper: Bool = false` field. All 4 hasNonRunChild branches in DocxReader (ins/del/moveFrom/moveTo) now append a typed `Revision` with the flag alongside the raw `unrecognizedChildren` capture. `Document.acceptRevision` / `.rejectRevision` detect the flag and delegate to new private `handleMixedContentWrapperRevision` helper that searches body paragraphs (incl. nested table cells) for the matching entry by name + opening-tag-only id match (codex P1 catch: nested bookmarks/comments with same id no longer false-hit), then either replaces rawXML with extracted inner content (accept on insertion/moveTo, reject on deletion/moveFrom) or removes the entry entirely. Pre-fix the typed Revision was missing → MCP `get_revisions` / `accept_*_revision` / `reject_*_revision` tools couldn't see the wrapper but raw XML still emitted on save.

#### R3-NEW-5 — `nextBookmarkId` calibration recurses into tables, headers, footers, footnotes, endnotes

Replaced the early body-only top-level `.paragraph` scan with a comprehensive post-load calibration after all parts are parsed. New private `walkAllParagraphs(in:visit:)` recursively visits paragraphs across body (recursing into tables, nested tables — codex P1 catch — and content controls), headers, footers, footnotes, and endnotes. Pre-fix calibration ran before headers/footers/notes were even loaded AND only saw body top-level paragraphs → bookmarks in table cells / headers / etc. caused false-success calibration → `insertBookmark` allocated id 1 → silent collision with source ids.

#### R3-NEW-6 — XML attribute escape closes rStyle injection sink + audit

Added `fileprivate func escapeXMLAttribute(_ s: String) -> String` in Run.swift (5 chars: `& < > " '`). Routed `RunProperties.toXML` rStyle / color / fontName emits through it. Codex P1 catch: `RunProperties.toChangeXML` (parallel emit path inside `<w:rPrChange>`) was emitting `color` unescaped while `fontName` was already escaped — fixed parity. Audit table comment block in `Issue56R3StackTests.swift` enumerates every direct-emit site across Run.swift / Hyperlink.swift / Paragraph.swift / Footer.swift / Revision.swift / DocxWriter.swift, marked ESCAPED or SAFE-BY-CONSTRUCTION. Pre-fix a malicious source `<w:rStyle w:val='x"/><inj/><w:dummy w:val="y'/>` round-tripped as 3 sibling elements → Word schema reject (and a confidentiality vector if attacker could inject revision authors etc.). Future cleanup (out of R3 scope): consolidate the 6 parallel escape helpers into a shared `XMLEscape.swift`.

### Fixed — 1 P1 follow-up

- **D-3** — `parseHyperlink` now also captures `XMLElement.namespaces` (the separate xmlns: declaration collection in Foundation XMLElement) into `rawAttributes` with the `xmlns:` prefix prepended. Pre-fix `<w:hyperlink xmlns:vendor="..." vendor:custom="x">` round-tripped with the prefixed attribute but lost its namespace declaration → Word schema rejected the unbound prefix.

### Breaking changes

- **D-8 / Hyperlink.id format change introduced in v0.19.3 (P1-7)** — `Hyperlink.id` now follows the format `<rId-or-anchor-or-hl>@<position>` (e.g. `rId5@7`) instead of the v0.19.2 format `<rId-or-anchor-or-hl>` (e.g. `rId5`). This change shipped in v0.19.3 to give two hyperlinks sharing one `r:id` distinct ids — a correctness fix for MCP tools that find / edit / delete hyperlinks by id. **Callers that stored pre-v0.19.3 ids and look them up after upgrade will get nil**. Mitigation: re-parse documents under v0.19.4 to refresh the id cache. No alias / backwards-compatibility shim is provided; the v0.19.3 release is < 7 days old at write time so very little production storage exists.

### Tests

- 12 new tests in `Tests/OOXMLSwiftTests/Issue56R3StackTests.swift` covering each P0 / P1 fix
- Suite total: 582 tests pass / 1 skipped / 0 failures (570 v0.19.3 baseline + 12 new R3 tests, zero regressions)
- Codex CLI scoped verify ran after each P0 fix; flagged P1s fixed inline before commit (R3-NEW-4 nested w:id substring match, R3-NEW-5 nested-table walker, R3-NEW-6 toChangeXML color escape parity)

## [0.19.3] - 2026-04-26

### Fixed — 8 P0 + 3 must-fix P1 from PsychQuant/che-word-mcp#56 round 2 verify

The v3.13.2 release shipped on top of v0.19.2 and went through a second 6-AI cross-verification round (https://github.com/PsychQuant/che-word-mcp/issues/56#issuecomment-4320157395). Five of six reviewers (codex / logic / regression / security / devil's advocate) returned BLOCK; the requirements reviewer's PASS was overturned on every F1–F4 with concrete refutations. v0.19.3 closes the 8 P0 + 3 must-fix P1 in four batches.

#### Batch A — Hyperlink suite

- **P0-1** — `Hyperlink.external` / `.internal` produce hyperlink-styled runs again. v0.19.2 walked `runs` directly without applying the legacy hardcoded `<w:rStyle Hyperlink>` / `0563C1` color / single underline → all 5 MCP `insert_*hyperlink` tools rendered without visual styling. New `RunProperties.rStyle` field carries the style reference; `Hyperlink.makeStyledRun(text:)` builds runs with the Hyperlink character style + blue + underline.
- **P0-2** — `parseHyperlink` no longer lists `w:tgtFrame` / `w:docLocation` as recognized attributes. They had no typed `Hyperlink` field and the writer never emitted them, so v0.19.2 silently dropped vendor / browser-target attributes on round-trip. They now flow into `rawAttributes` and emit via the alphabetical loop.
- **P0-3** — New `HyperlinkChild` enum + `Hyperlink.children: [HyperlinkChild]` preserve source-document order between `<w:r>` and non-run children. `<w:hyperlink><w:r>A</w:r><w:sdt>X</w:sdt><w:r>B</w:r></w:hyperlink>` now round-trips A → SDT → B (was A → B → SDT). Reader populates `children` while keeping `runs` / `rawChildren` for backward-compat reads.
- **P1-7** — `Hyperlink.id` is now `<rId-or-anchor-or-hl>@<position>` so two hyperlinks sharing a single relationship id (legitimate when two anchors target the same URL) parse with distinct ids. MCP tools that find / edit / delete hyperlinks by id again hit the right hyperlink.

#### Batch B — Sort path completeness

- **P0-4** — `Paragraph.toXMLSortedByPosition` now emits `contentControls` after the position-indexed children. Source paragraphs with `<w:sdt>` + any positioned child no longer drop the SDT on save.
- **P0-5** — Sort path also emits the legacy `commentIds` / `footnoteIds` / `endnoteIds` / `hasPageBreak` / legacy `bookmarks` collections. The pre-fix doc-comment claimed they would emit AFTER but the code dropped them entirely — `insert_comment` / `insert_footnote` on a bookmarked source paragraph silently lost the comment / footnote. Each legacy collection is skipped only when its positioned variant is non-empty (Reader keeps both populated; emitting both would double the markers).
- **P0-8** — `hasSourcePositionedChildren` now also treats any run or hyperlink with `position > 0` as a source-loaded signal. Pre-fix a source paragraph with `<w:r>A</w:r><w:hyperlink>L</w:hyperlink><w:r>B</w:r>` (no other markers) routed to legacy → "A B L" output. Now routes to sort.

#### Batch C — Revision wrapper coverage

- **P0-6** — Reader always appends a `Revision` entry on `<w:ins>` / `<w:del>` / `<w:moveFrom>` / `<w:moveTo>` regardless of whether the inner concatenated text is empty. Pre-fix the `if !insertedText.isEmpty` guard meant insertions of pure non-text content (`<w:tab/>`, `<w:br/>`, `<w:drawing>`, `<w:fldChar>`) yielded no revision, the sort-path grouping fell back to a naked `<w:r>`, and the wrapper silently disappeared (regression vs the v3.12.0 #45 Track Changes feature).
- **P0-7** — When a revision wrapper contains any non-`<w:r>` direct child (`<w:hyperlink>`, `<w:sdt>`, `<w:fldSimple>`, `<mc:AlternateContent>`), Reader now captures the whole wrapper verbatim into `unrecognizedChildren` at the wrapper's position. The sort path emits it byte-for-byte. Track Changes flow "user inserted a hyperlink while review mode was on" now round-trips with the hyperlink intact. Trade-off: wrappers with mixed content lose the per-run typed editable surface; pure-run wrappers retain full typed editing as before. Helper: new private `DocxReader.hasNonRunChild(_:)`.

#### Batch D — Bookmark hardening

- **P1-1** — `DocxReader.read(from:)` scans `paragraph.bookmarks` and `paragraph.bookmarkMarkers` after parsing the body, computes the max source bookmark id, and bumps `WordDocument.nextBookmarkId` past it. Pre-fix the counter started at 1 regardless of source content; F2's marker sync turned the previously-latent collision (silent drop) into an active bug (silent overwrite, possible Word schema-reject). `nextBookmarkId` is now `internal`.
- **P1-4** — `appendBookmarkSyncingMarkers` only appends to `bookmarkMarkers` when the paragraph already routes to sort path (`hasSourcePositionedChildren == true`). Pure API-built paragraphs keep `bookmarks`-only emit, restoring the v3.12.0 wrap-around semantic where `addBookmark("foo")` spans the existing run text. F2 had blindly added markers everywhere, downgrading API-path bookmarks to zero-width point bookmarks at paragraph end. `Paragraph.hasSourcePositionedChildren` is now `internal`.

### Test coverage

570 tests pass (557 from v0.19.2 + 13 new in `Issue56RoundtripCompletenessTests`), 1 skipped, 0 failures. New tests are end-to-end Reader → Writer round-trip cases (vs v0.19.2's API-only construction) so the Reader-side filter bugs (P0-2 / P0-7) are now exercised.

### No breaking changes for downstream

All new fields default to empty (`children: []`, `rStyle: nil`, etc.). API-built objects produce byte-equivalent pre-fix output for round-trip-safe paths; the only intentional behavior changes (P0-1 styling, P1-4 bookmark semantics) restore v3.12.0 contracts that v0.19.2 had silently broken. Existing 218+ MCP tools in che-word-mcp are unchanged.

### Follow-up items deferred

The round 2 verify also surfaced 5 non-must-fix P1, 9 P2, and 8 P3 items (devil's advocate NEW-A through NEW-G plus security defense-in-depth and pre-existing non-blocking items). These will be filed as separate follow-up issues for staged remediation; v0.19.3 ships only the must-fix subset to land #56's lossless round-trip contract on the v3.13.x release line.

## [0.19.2] - 2026-04-26

### Fixed — 4 blocking findings from PsychQuant/che-word-mcp#56 verification (F1–F4)

The v3.13.1 release of che-word-mcp shipped on top of v0.19.1 and went through 6-AI cross-verification. Five of the six reviewers initially marked the four #56 Expected requirements as FULLY addressed; the Devil's Advocate reviewer downgraded all four to PARTIAL after surfacing 4 blocking sub-issues that the existing smoke tests didn't cover (concat-text SHA256 + element-count parity miss run-property loss, marker desync, revision wrapper drop, and per-part namespace strip). v0.19.2 fixes all four.

**F1 — `Hyperlink.toXML()` ignored Reader-collected runs / rawAttributes / rawChildren** (`Sources/OOXMLSwift/Models/Hyperlink.swift:151-187`). v0.19.0 added the hybrid model fields but the writer kept emitting a hardcoded single-run blue-underlined `Hyperlink`-styled `<w:r>` regardless of source. Inner-run formatting (bold/italic/color/font), unmodeled `<w:hyperlink>` attributes (`w:tgtFrame`, `w:docLocation`, vendor extensions), and non-Run direct children (nested SDT) were all silently dropped on every round-trip. Rewritten to iterate `runs` (preserving each `RunProperties` via `Run.toXML()`), emit `rawAttributes` alphabetically (skipping any name colliding with a typed attribute), and append `rawChildren` verbatim. Empty-`runs` (API-built path) falls back to the legacy hardcoded styled-run template.

**F2 — `addBookmark` / `deleteBookmark` did not sync `bookmarkMarkers`** (`Sources/OOXMLSwift/Models/Document.swift:1607-1644`). Source-loaded paragraphs always go through `Paragraph.toXMLSortedByPosition` because their existing markers are non-empty. The mutation API only updated `Paragraph.bookmarks` (the typed list), not `Paragraph.bookmarkMarkers` (the position-indexed list the writer actually consults). Result: new bookmarks added via API silently dropped on save (typed entry created but writer never emitted them); deletes left zombie `<w:bookmarkStart w:id="N" w:name=""/>` markers because `emitBookmarkMarker` looked up the deleted bookmark's name via `?? ""` fallthrough. New helper `appendBookmarkSyncingMarkers(to:bookmark:)` is the single insertion entry point, computing `position = max(existing positions) + 1` (start) and `+2` (end) so new bookmarks always land at paragraph tail. `deleteBookmark` now also runs `bookmarkMarkers.removeAll { $0.id == removed.id }`.

**F3 — `<w:ins>` / `<w:del>` / `<w:moveFrom>` / `<w:moveTo>` Reader did not assign `position` or `revisionId` to inner runs** (`Sources/OOXMLSwift/IO/DocxReader.swift:597-684`). Pre-fix, every wrapper-internal run was appended to `paragraph.runs` with `position` defaulting to 0, so source-loaded paragraphs with revision tracking sorted all inserted/moved runs to paragraph front (NEW-1 in the verify report — devil's advocate caught this by comparing line 590 normal `<w:r>` handling against lines 606/650/672). The wrapper element itself was also dropped because the sort-by-position emit (Paragraph.swift:418) emitted runs individually rather than re-grouping by `revisionId`. Two-part fix: Reader assigns `parsedRun.position = childPosition` AND `parsedRun.revisionId = revId` in all four cases; Writer's sort path now uses a `PositionedEntry` enum (`.run(Run)` vs `.xml(String)`) so a post-sort pass can group consecutive `.run` entries with the same `revisionId` and wrap them in a single `<w:ins>` / `<w:del>` / `<w:moveFrom>` / `<w:moveTo>` block via `Revision.toOpeningXML()` / `toClosingXML()`. Track Changes round-trips intact for source-loaded documents (the v3.12.0 #45 feature now composes correctly with #56's source-load infrastructure).

**F4 — Namespace preservation only covered `word/document.xml`** (NEW-2 in the verify report). v0.19.0's `documentRootAttributes` plumbing solved the unbound-prefix problem for the document body but headers, footers, footnotes, and endnotes each still used hardcoded namespace templates. document-class documents have 6 headers with VML watermarks that frequently declare `mc`/`wp`/`w14`/`w15` beyond the hardcoded 5-namespace template — those declarations were silently dropped on round-trip. New `ContainerRootTag.render(elementName:attributes:)` helper generalizes the document-level `renderDocumentRootOpenTag` pattern over any container root element. Reader's `parseDocumentRootAttributes` is now the thin wrapper over a generalized `parseContainerRootAttributes(from:rootElementOpenPrefix:)`. Each of `Header`, `Footer`, `FootnotesCollection`, `EndnotesCollection` gains a `rootAttributes: [String: String]` field; Reader populates from raw bytes per part; their `toXML()` methods consult it and fall back to element-specific defaults (header/footer = 5-namespace VML template; footnotes/endnotes = 2-namespace minimal) when empty. API-built parts emit byte-identical pre-fix output; source-loaded parts round-trip every declaration verbatim.

### Test coverage

557 tests pass (548 from v0.19.1 + 9 new in `Issue56FollowupTests`), 1 skipped, 0 failures. New tests cover each F1–F4 fix plus their fallback behaviors (empty-runs hyperlink, empty-rootAttributes container).

### No breaking changes

All new fields default to empty (`runs: []`, `rootAttributes: [:]`, `revisionId: nil`). API-built objects produce byte-identical pre-fix output. Existing 218+ MCP tools in che-word-mcp are unchanged.

## [0.19.1] - 2026-04-25

### Fixed — pPr double-emission on Phase 4 sort-by-position round-trip (Refs PsychQuant/che-word-mcp#56 follow-up)

Found while running the v0.19.0 round-trip suite against a 570-paragraph document fixture. The new sort-by-position emit added in v0.19.0 silently captured `<w:pPr>` into `Paragraph.unrecognizedChildren` because `parseParagraph` had no explicit `case "pPr": break` branch — pPr was already consumed by the dedicated `parseParagraphProperties(from:)` call above the child walker, but it then fell into `default` in the switch and got captured AGAIN as a verbatim raw-carrier.

Symptom: `<w:pPr>` got written twice on save (once via the legacy pPr block at the top of `Paragraph.toXMLSortedByPosition`, once verbatim from `unrecognizedChildren`). xmllint accepts the duplicate (Word ignores the second pPr per ECMA-376), and text content remained intact, but `unrecognizedChildren` count ballooned every round-trip (document: 799 → 1333 entries, +534 spurious pPr captures across 570 paragraphs). File size grew by ~1 KB per paragraph per round-trip.

Fix: 1-line case branch — `case "pPr": break` — stops pPr falling through to the default raw-capture path. Source data: 799 → 229 entries (only oMath, the legitimate raw-carriers). Round-trip: 229 → 229 ✓.

Regression test: `testParseParagraphSkipsPPrInChildWalker` asserts `parseParagraph` never adds `<w:pPr>` to `unrecognizedChildren`.

### Test coverage

548 tests pass (1 skipped, 0 failures).

## [0.19.0] - 2026-04-25

### Fixed — `document.xml` lossless round-trip (Refs PsychQuant/che-word-mcp#56, P0)

Fixes the critical regression where `save_document` silently corrupts `word/document.xml` on every body-mutating MCP call. A trivial `open → insert_paragraph → save` on a typical Word document used to strip 32 of 34 namespace declarations from the `<w:document>` root, wipe 100% of `<w:bookmarkStart>` bookmarks, and drop 354 `<w:t>` text nodes living inside `<w:hyperlink>` / `<w:fldSimple>` / `<mc:AlternateContent>` wrappers (TOC anchor text, cross-reference placeholders, table caption SEQ fields, math notation). All other 41 OOXML parts byte-equal — only `document.xml` itself became invalid.

Three orthogonal root causes addressed in 5 phases (all bundled — splitting Phase 1 alone would change the failure mode from "XML invalid" to "XML valid but text/bookmarks gone", a worse UX):

**Phase 1 — Document root namespace preservation.**
- New `WordDocument.documentRootAttributes: [String: String]` capturing every `xmlns:*` declaration plus `mc:Ignorable` from the source `<w:document>` root.
- `DocxReader.read(from:)` extracts attributes via raw-bytes parser (bypasses libxml2's silent xmlns drop on unused prefixes).
- `DocxWriter.writeDocument` rebuilds the open tag from the captured map, falling back to `xmlns:w` + `xmlns:r` only when the dictionary is empty (preserves create-from-scratch behavior).

**Phase 2 — Bookmark Reader parsing + range markers.**
- New `BookmarkRangeMarker` (kind: start/end, id, position) on `Paragraph.bookmarkMarkers`.
- `DocxReader` paragraph walker now parses `<w:bookmarkStart w:id w:name/>` and `<w:bookmarkEnd w:id/>` (previously zero hits — the `Bookmark` model existed but was write-only).

**Phase 3 — Wrapper hybrid model (typed editable surface + raw passthrough).**
- `Hyperlink` gains `runs: [Run]`, `rawAttributes: [String: String]`, `rawChildren: [String]`, `position: Int`. Existing `text: String` becomes a computed property `runs.map { $0.text }.joined()` for backward compat with existing call sites (zero breaking changes for downstream consumers reading `hyperlink.text`).
- New `FieldSimple` model: `instr: String` + `runs: [Run]` + `rawAttributes` + `position`. `w:instr` whitespace preserved exactly.
- New `AlternateContent` model: `rawXML: String` (verbatim source for byte-equivalent emit) + `fallbackRuns: [Run]` (typed editable mirror of `<mc:Fallback>` content). Documented Non-Goal: edits to `fallbackRuns` may diverge from `<mc:Choice>` content (Word reconciles per its own rules).
- `DocxReader.parseHyperlink` / `parseFieldSimple` / `parseAlternateContent` helpers.

**Phase 4 — `<w:p>` child schema completeness + Writer sort-by-position emit.**
- 6 new raw-carrier types: `CommentRangeMarker`, `PermissionRangeMarker`, `ProofErrorMarker`, `SmartTagBlock`, `CustomXmlBlock`, `BidiOverrideBlock` (each with `position: Int`).
- New `Paragraph.unrecognizedChildren` fallback collection — any `<w:p>` direct child whose local name does not match any typed parser or registered raw-carrier survives the round-trip with verbatim XML + position. Surfaces ECMA-376 spec gaps without silent drops.
- `Run.position: Int` added so direct-child runs participate in sort-by-position emit.
- `Paragraph.toXML()` refactored: when any source-loaded marker collection is non-empty, dispatches to `toXMLSortedByPosition()` which collects `(position, xml)` tuples from every parallel array, sorts by position, and emits in source order. API-built paragraphs (no source markers) keep the legacy emit path — zero breaking changes for existing tools.
- Reader paragraph walker uses `defer { childPosition += 1 }` to assign source-document order positions to every direct child (typed or raw).

**Phase 5 — Test fixture dual-track + tool-mediated edit safety.**
- New `LosslessRoundTripFixtureBuilder` synthesizes a 50–100 KB `.docx` exercising every code path the new Reader / Writer pair must preserve (5+ bookmarks, 3 hyperlinks, 2 fldSimple, 1 AlternateContent, 12 xmlns + mc:Ignorable on root, mixed runs/wrappers across 6 paragraphs).
- New `DocumentXmlLosslessRoundTripTests` (8 tests) covering namespace preservation, bookmark round-trip, hyperlink runs + raw passthrough, FieldSimple SEQ caption, AlternateContent math block, comment range markers, interleaved-children sort-by-position emit, and the builder fixture as a CI regression.
- `WordDocument.replaceText` extended to walk `Hyperlink.runs`, `FieldSimple.runs`, `AlternateContent.fallbackRuns` so tool-mediated edits inside structural wrappers SHALL apply (no silent failure — the v3.12.0 `replace_text` regression where edits inside hyperlinks / SEQ Table captions / math fallbacks returned success but produced no change).

**Test coverage:** 546 ooxml-swift tests pass with 0 failures (8 new tests added by this change).

**Breaking changes:** None. `Hyperlink.text` is now a computed property but observationally equivalent for read access; the setter collapses to single-Run (matching pre-fix multi-run-overwrite behavior).

## [0.18.0] - 2026-04-25

### Added — Track Changes write-side: 5 revision generators + writer extensions (Refs PsychQuant/che-word-mcp#45)

Closes the WRITE-side gap for tracked revisions. Reader infrastructure already populated `paragraph.revisions` from `<w:ins>` / `<w:del>` / `<w:moveFrom>` / `<w:moveTo>` / `<w:rPrChange>` / `<w:pPrChange>` markup, but the writer ignored `paragraph.revisions` entirely — meaning programmatically-added revisions never reached the saved `.docx`. v0.18.0 fills the gap with 6 new `WordDocument` methods and a writer that emits proper revision wrappers.

**New `WordDocument` methods:**

- `allocateRevisionId() -> Int` — scans `revisions.revisions` for max id; returns max+1 (or 1 when empty). Mirrors v0.15.0 `allocateSdtId()` deterministic max+1 pattern.
- `insertTextAsRevision(text:atParagraph:position:author:date:) throws -> Int` — splits the run at `position` (preserves prior + post text + formatting), inserts a new `<w:ins>`-wrapped run, returns allocated revision id.
- `deleteTextAsRevision(atParagraph:start:end:author:date:) throws -> Int` — splits straddling runs at boundaries; tags middle runs with the revision id; writer wraps them with `<w:del>` and substitutes `<w:t>` → `<w:delText>`.
- `moveTextAsRevision(fromParagraph:fromStart:fromEnd:toParagraph:toPosition:author:date:) throws -> (fromId: Int, toId: Int)` — allocates two adjacent ids (`N` and `N+1`); emits paired `<w:moveFrom>` (source) and `<w:moveTo>` (destination). Single-paragraph moves rejected as out of scope.
- `applyRunPropertiesAsRevision(atParagraph:atRunIndex:newProperties:author:date:) throws -> Int` — replaces run formatting; captures previous `RunProperties` for the revision; writer emits `<w:rPrChange>` inside `<w:rPr>`.
- `applyParagraphPropertiesAsRevision(atParagraph:newProperties:author:date:) throws -> Int` — replaces paragraph formatting; captures previous `ParagraphProperties`; writer emits `<w:pPrChange>` inside `<w:pPr>`.

All 5 generators guard `isTrackChangesEnabled()` and throw new `WordError.trackChangesNotEnabled` when off — no auto-enable side effect (per design decision: explicit `enable_track_changes` required to avoid hidden state mutation).

All 5 generators resolve author via 3-tier fallback: explicit non-empty arg → `revisions.settings.author` → `"Unknown"`. They mark `word/document.xml` dirty.

**New typed Run/Paragraph fields linking runs to revisions:**

- `Run.revisionId: Int?` — id of the wrapping `<w:ins>` / `<w:del>` / `<w:moveFrom>` / `<w:moveTo>` revision.
- `Run.formatChangeRevisionId: Int?` — id of the format-change revision whose `previousFormat` describes this run's pre-mutation state. Orthogonal to `revisionId`.
- `Paragraph.paragraphFormatChangeRevisionId: Int?` + `Paragraph.previousProperties: ParagraphProperties?` — pair carrying paragraph-level format change metadata.

**Writer extensions in `Paragraph.toXML()`:**

- Groups consecutive runs sharing the same `revisionId` and emits a single `<w:ins>` / `<w:del>` / `<w:moveFrom>` / `<w:moveTo>` wrapper around the group (instead of one wrapper per run). Multi-run wrapping produces `<w:ins ...><w:r>A</w:r><w:r>B</w:r><w:r>C</w:r></w:ins>`.
- Substitutes `<w:t>` with `<w:delText xml:space="preserve">` when wrapping deletion-typed revisions.
- Emits `<w:rPrChange>` inside a run's `<w:rPr>` when the run carries `formatChangeRevisionId` matching a `.formatChange` revision in `paragraph.revisions`.
- Emits `<w:pPrChange>` inside a paragraph's `<w:pPr>` when the paragraph carries `paragraphFormatChangeRevisionId` matching a `.paragraphChange` revision.

**WordError additions (additive):**

- `case trackChangesNotEnabled` — guard violation when `as_revision: true` is passed but track changes is off.

### Tests

- 525 baseline + 13 net new = **538/538 tests pass**, 1 skipped:
  - 24 `RevisionGenerationTests` covering all 5 generators (insertion run-splitting, deletion boundary splits, move adjacent-id allocation, format change rPrChange/pPrChange emission, error guards, author fallback chain)
  - Multi-run wrapping verified produces single `<w:ins>` containing 3 `<w:r>` siblings
  - `<w:t>` → `<w:delText>` substitution verified

### Migration

Additive release — no API changes to existing methods. `Paragraph.toXML()` behavior for runs without `revisionId` set is unchanged. New `Run` fields default to `nil` so programmatic `Run(text:)` constructions remain Equatable-equal to previous releases.

## [0.14.0] - 2026-04-24

### Added — Run rawElements carrier for unknown OOXML elements (Refs PsychQuant/che-word-mcp#52)

`Run` typed model gains `public var rawElements: [RawElement]?` field carrying verbatim XML for unknown direct children of `<w:r>` (e.g., `<w:pict>` VML watermarks, `<w:object>` OLE embeds, `<w:ruby>` annotations). New `public struct RawElement: Equatable` with `name: String` + `xml: String` fields.

`DocxReader.parseRun` now collects unknown children into `rawElements` (recognized typed kinds — `rPr`, `t`, `drawing`, `oMath`, `oMathPara` — are skipped because they're already captured into typed fields). When no unknown children, `rawElements` stays `nil` (NOT empty array) so programmatic Run construction without rawElements remains Equatable-equal to reader-loaded Runs.

`Run.toXML()` emits typed children in fixed order, then appends rawElements verbatim before `</w:r>`. Empty-text Runs with rawElements (typical <org> watermark structure: `<w:r>` → `<w:rPr>` → `<w:pict>` with no `<w:t>`) suppress the synthetic empty `<w:t>` to avoid spurious empty text nodes in Word output.

### Added — Header/Footer namespace declarations for VML preservation

`Header.toXML()` and `Footer.toXML()` now declare `xmlns:v` (VML), `xmlns:o` (Office), `xmlns:w10` (Word) at the `<w:hdr>` / `<w:ftr>` root so descendant `<v:shape>` / `<o:lock>` / `<w10:wrap>` resolve when the saved `header*.xml` is re-read. Required for round-trip of preserved VML watermarks.

### Added — `updateAllFields(isolatePerContainer:)` opt-in flag (Refs #52, deferred from #54)

`WordDocument.updateAllFields` gains `isolatePerContainer: Bool = false` parameter. Default `false` preserves prior global-counter-sharing behavior across all container families. When `true`, each container family (body / each header / each footer / footnotes collection / endnotes collection) maintains independent SEQ counter dicts — body's `Figure 3` does NOT increment a header's `Figure` counter.

The returned `[String: Int]` reflects body's final counter state. Per-container final values are reflected in the SEQ runs' rawXML (callers needing per-container introspection can inspect the cached `<w:t>` values directly).

### Tests

- 408 baseline + 7 net new = **451/451 tests pass** across 3 phases:
  - 3 `RunRawElementPreservationTests` (Phase A: VML round-trip, multiple unknowns, Equatable nil-equivalence)
  - 2 `HeaderFooterByteEqualityWithVMLTests` (Phase B: updateAllFields preservation, updateHeader documented limitation)
  - 2 `UpdateAllFieldsCounterIsolationTests` (Phase C: default sharing, isolation flag)
- 6 XCTSkip (pre-existing fixture-gated tests + 1 documented updateHeader API design boundary)

### Compatibility

- **Public API additions** — all opt-in; no removed APIs:
  - `RawElement` struct (new)
  - `Run.rawElements` field (default nil)
  - `updateAllFields(isolatePerContainer:)` parameter (default false)
- **Behavior changes**:
  - DocxReader: previously-dropped unknown Run children now preserved in `Run.rawElements`. Round-trip now byte-preserves VML watermarks / OLE objects in headers/footers. Programmatic callers comparing `Run` instances post-parse will see populated `rawElements` where previously the data was silently lost
  - Header/Footer XML root tags now declare additional namespaces — observable in saved `word/header*.xml` / `word/footer*.xml` byte content
- `DocxReader.parseRun` access changed from `private` to `internal` for `@testable` consumers

### Refs

- PsychQuant/che-word-mcp#52 — Header.toXML raw-XML preservation (closes the v3.7.1 known-limitation paragraph)

## [0.13.5] - 2026-04-24

### Added — Path traversal security baseline (closes che-word-mcp#55)

`isSafeRelativeOOXMLPath()` validator at `Sources/OOXMLSwift/IO/PathValidator.swift`. Defense-in-depth: applied at parse boundary (DocxReader header/footer rel loops) AND at property setters (`Header.originalFileName` / `Footer.originalFileName` `didSet` observers).

Pre-fix, `_rels/document.xml.rels` `Target` attribute flowed unsanitized into `URL.appendingPathComponent` (does NOT normalize `..`) AND into `Header.originalFileName` used at write time. Malicious .docx could read OR write outside `word/` directory at user UID.

Validator rejects: empty / >256 chars (DoS guard), absolute paths, parent traversal (including URL-encoded `%2e%2e` `%2f` `%5c`), control chars (NUL, newlines, < 0x20, 0x7F). Accepts non-ASCII Unicode in printable range.

10 new `PathTraversalSecurityTests` scenarios.

### Added — Multi-instance Header/Footer auto-suffix (closes che-word-mcp#53)

`addHeader()` / `addHeaderWithPageNumber()` / `addFooter()` / `addFooterWithPageNumber()` now call new private `allocateHeaderFileName(for:)` / `allocateFooterFileName(for:)` helpers that auto-suffix the fileName. Multi-instance `.default`-type adds now produce `header1.xml`, `header2.xml`, `header3.xml` instead of all collapsing to `header1.xml`.

Pre-fix: latent bug where `addHeader()` × 2 with default type both produced `Header.fileName == "header1.xml"`. On disk: h2 overwrote h1; in #42 dirty-bit Sets they collapsed to one entry.

Reader-loaded path unchanged (`originalFileName` already populated from `rel.target`). 7 new `MultiInstanceHeaderFooterTests` scenarios.

### Changed — `updateAllFields` coverage extensions (closes che-word-mcp#54)

Bundles 4 sub-findings from #42 verification:

1. **Regex schema-drift detection**: `rewriteCachedResult` now returns `(rewritten: String, didMatch: Bool)`. When `didMatch == false` and a SEQ field with `cachedResultRunIdx` was present, emit stderr warning that cached value may be stale.
2. **Counter-scope documentation**: `updateAllFields()` doc-comment explains SEQ counters are global across body / headers / footers / notes (differs from Word F9 per-section isolation). `isolatePerContainer` flag deferred.
3. **Header-SEQ no-op test**: snapshot-delta assertion confirms updateAllFields adds nothing to modifiedParts when cached value already matches.
4. **Footnote/endnote round-trip tests**: byte-equality verification for note-parts mirrors v0.13.4's header round-trip.

3 new `UpdateAllFieldsCoverageTests` scenarios.

### Tests

- 408 baseline + 36 net new = **444/444 tests pass** across 3 issues:
  - 10 `PathTraversalSecurityTests` (#55)
  - 7 `MultiInstanceHeaderFooterTests` (#53)
  - 3 `UpdateAllFieldsCoverageTests` (#54)
  - Plus dirty-bit verify + earlier sessions
- 5 XCTSkip (pre-existing fixture-gated tests)

### Compatibility

- **No public API changes**. `isSafeRelativeOOXMLPath` is the only new public symbol; defaults preserve all prior behavior for existing callers.
- **Behavior changes**:
  - DocxReader silently drops headers/footers with unsafe rel.target (with stderr warning) — was previously vulnerable
  - `addHeader()` × N with default type now produces sequential fileNames — was silently colliding
  - `updateAllFields` emits stderr warnings on regex schema drift — was silent

### Refs

- PsychQuant/che-word-mcp#53, #54, #55 (all opened during #42 verification on 2026-04-24)

## [0.13.4] - 2026-04-24

### Fixed — `updateAllFields` honest dirty-bit propagation (closes che-word-mcp#42)

Pre-v0.13.4 `WordDocument.updateAllFields` (introduced v0.10.0 for SEQ counter recomputation) **unconditionally** marked every header/footer/footnote/endnote path into `modifiedParts` regardless of whether any SEQ field was actually found there:

```swift
// Pre-v0.13.4 (BROKEN):
modifiedParts.insert("word/document.xml")
for header in headers { modifiedParts.insert("word/\(header.fileName)") }
for footer in footers { modifiedParts.insert("word/\(footer.fileName)") }
// ...always, even when no SEQ in any header
```

Once a header path is in `modifiedParts`, overlay-mode `DocxWriter` re-emits it via `Header.toXML()` — which only knows about typed `paragraphs[]` and silently drops VML watermarks, drawings, and any non-paragraph raw XML. Result on document: 3923-byte VML watermark header → 318-byte `<w:p/>` stub. **P0 silent data loss** on every academic template workflow that called `update_all_fields`.

### Architecture

`processParagraph` now returns `Bool` indicating whether any SEQ field's cached result was actually rewritten. Each container (body / headers / footers / footnotes / endnotes) tracks its own dirty bit during the scan. Only containers with a confirmed SEQ rewrite get inserted into `modifiedParts`:

```swift
// v0.13.4+ (CORRECT):
var bodyDirty = false
for i in 0..<body.children.count {
    if processParagraph(&para, ...) { bodyDirty = true }
}
var dirtyHeaderFiles: Set<String> = []
for i in 0..<headers.count {
    var headerDirty = false
    for j in 0..<headers[i].paragraphs.count {
        if processParagraph(&para, ...) { headerDirty = true }
    }
    if headerDirty { dirtyHeaderFiles.insert(headers[i].fileName) }
}
// ... same for footers/footnotes/endnotes ...
if bodyDirty { modifiedParts.insert("word/document.xml") }
for fileName in dirtyHeaderFiles { modifiedParts.insert("word/\(fileName)") }
```

Additionally, `rewriteCachedResult` is now compared with the original — if the rewritten string equals the input (e.g., counter value didn't actually change), no rewrite is recorded.

### Tests

- `WordDocumentUpdateAllFieldsHeaderPreservationTests.swift` (NEW) — 4 scenarios:
  - `testHeaderWithoutSEQNotMarkedDirty` — body has SEQ, header has only paragraphs → header NOT in modifiedPartsView
  - `testHeaderWithSEQIsMarkedDirty` — header contains SEQ → header IS in modifiedPartsView
  - `testFooterWithoutSEQNotMarkedDirty` — same logic mirrors footers
  - `testUpdateAllFieldsNoSEQAnywhereDoesNotAddToModifiedParts` — true no-op snapshot test
- **407/407 tests pass** (was 403 → +4).

### Known limitation (out of scope for this fix)

When a header DOES legitimately contain a SEQ field (rare — e.g., chapter caption in running header), it still re-emits via `Header.toXML()` which strips co-located VML watermarks/drawings. This requires `Header.toXML()` itself to gain raw-XML preservation, which is a separate architectural change. Current behavior degrades gracefully: the dirty-bit fix eliminates the strip in the common case (no SEQ in header), and the rare edge case is logged for follow-up.

### Compatibility

- **Public API unchanged** — `updateAllFields()` signature identical; semantic guarantee strictly stronger.
- **Behavior change**: `modifiedPartsView` after `updateAllFields` is now a strict subset of the pre-v0.13.4 behavior. No existing test relied on the over-eager dirty marking; no consumer should break.

### Refs

- PsychQuant/che-word-mcp#42 — incident report and root-cause audit

## [0.13.3] - 2026-04-24

### Changed — Serial-only OOXML IO + allocator-based image rId assignment (Refs PsychQuant/che-word-mcp#41)

Two coordinated hardening changes for the `che-word-mcp-insert-crash-autosave-fix` SDD:

#### 1. `DocxReader.read` is now fully serial

Pre-v0.13.3 `DocxReader.swift:438-499` used `DispatchQueue.concurrentPerform` for parallel chunk parsing on bodies with `count >= 256`. Worker threads called `parseParagraph`/`parseTable` against shared libxml2-backed `XMLElement` nodes — libxml2 documents are NOT thread-safe at the document level. The comment "shared data 為唯讀" misjudged lazy-property-access risk on `XMLElement` child collections / attribute dicts.

More importantly, `recover_from_autosave` (che-word-mcp v3.6.0) requires re-parsing the same source bytes to produce identical in-memory state. Parallel chunk parsing introduces non-determinism, undermining the entire save-durability stack.

v0.13.3 removes the parallel block. Parsing is now a single serial loop. New regression test `SerialOnlyOOXMLTests.testNoParallelPrimitivesInOOXMLIO` greps `Sources/OOXMLSwift/IO/` for forbidden symbols (`concurrentPerform`, `withTaskGroup`, `DispatchQueue.global`, `DispatchQueue.async`, `Task.detached`) and asserts zero matches — prevents future regressions.

**Trade-off**: `open_document` on large theses (1000+ paragraphs) sees a 200-800ms regression vs v0.13.2. Acceptable for determinism guarantee. New `DocxReaderDeterminismTests` confirms `body.children.count` and paragraph text are identical across 5 repeated reads.

#### 2. `nextImageRelationshipId` delegates to allocator

`Document.swift:1023` `nextImageRelationshipId` was a naïve counter `4 + headers.count + footers.count + images.count`. Defensive hardening: now delegates to `nextRelationshipId` which already consults original rels via `RelationshipIdAllocator` in overlay mode (introduced v0.12.0).

The naïve counter happened to track the typed model in lockstep for most cases (because all 3 collections grow with assignments), but is fragile against any mismatched assignment — e.g., reader-loaded doc with hyperlinks/comments rels not counted by the formula. New tests in `RelationshipIdAllocatorMutationTests` cover reader-loaded doc + sequential insert + initializer-built doc baseline.

### Tests

- 397 baseline + 6 new = **403/403 tests pass**:
  - `RelationshipIdAllocatorMutationTests` (4 scenarios): reader-loaded non-collision, header+image collision regression, sequential inserts, initializer-built rId4 baseline
  - `SerialOnlyOOXMLTests` (1 scenario): grep-based regression test for parallel primitives
  - `DocxReaderDeterminismTests` (1 scenario): 300-paragraph fixture × 5 reads = identical output

### Compatibility

- **No public API change** — both changes are internal refactors. `DocxReader.read` signature unchanged; `nextImageRelationshipId` is internal.
- **Behavior change**: `open_document` perf regression on large bodies (200-800ms one-time cost per session). `nextImageRelationshipId` may now return higher rIds in edge cases (still collision-free, just not the lowest available).

### Refs

- PsychQuant/che-word-mcp#41 — sequential 3rd insert crash investigation
- Phase B of `che-word-mcp-insert-crash-autosave-fix` Spectra change

## [0.13.2] - 2026-04-23

### Fixed — Atomic-rename save (closes che-word-mcp#36)

Pre-v0.13.2 `DocxWriter.write(_:to:)` deleted the target file BEFORE computing the new bytes:

```swift
// Pre-v0.13.2 (BROKEN):
if FileManager.default.fileExists(atPath: url.path) {
    try FileManager.default.removeItem(at: url)        // ← STEP A: delete original
}
let data = try writeData(document)                      // ← STEP B: any throw here = data loss
try data.write(to: url)                                 // ← STEP C: non-atomic write
```

Three failure modes:
1. **Throw at STEP B** → original deleted, no recovery (the bug behind che-word-mcp#36 incident).
2. **Throw at STEP C** → file is partial / zero-byte.
3. **SIGKILL between A and C** → file gone, no `.bak`, no rollback.

### Architecture

`write(_:to:)` now follows the atomic-rename pattern used by every durable file system writer:

```swift
// v0.13.2+ (CORRECT):
let data = try (compute new bytes — overlay or scratch mode)
let tempURL = url.appendingPathExtension("tmp.\(UUID().uuidString)")
defer { try? FileManager.default.removeItem(at: tempURL) }     // cleanup on throw
try data.write(to: tempURL)
let handle = try FileHandle(forWritingTo: tempURL)
try handle.synchronize()                                       // fsync
try handle.close()
_ = try FileManager.default.replaceItemAt(url, withItemAt: tempURL,
                                          backupItemName: nil, options: [])
```

Properties:
- **Atomicity** — `replaceItemAt` uses POSIX `rename(2)` on same volume (kernel-atomic), copy+delete on cross-volume (Foundation fallback). External observers see either full original or full new bytes.
- **Throw-safe** — any throw at any step leaves `url` byte-preserved. Temp file cleaned up via `defer`.
- **fsync** — bytes flushed to disk before rename, so power loss after rename guarantees the new bytes are durable.

### Tests

- `AtomicSaveTests.swift` (NEW) — 6 tests:
  - `testSuccessfulSaveReplacesTargetAtomically` — happy path, SHA256 transitions cleanly.
  - `testThrowMidWritePreservesOriginalAndNoOrphanTempRemains` — read-only parent dir → write throws → original intact + no orphan tmp.
  - `testProcessKilledMidWritePreservesOriginal` — planted orphan tmp survives next write; original SHA256 invariant preserved across simulated SIGKILL.
  - `testFreshWriteToNonExistentPath` — fresh write produces only the target (no orphans).
  - `testTargetIsAlwaysObservableDuringSuccessfulWrite` — concurrent observer polling `fileExists(atPath:)` NEVER sees target absent during write (RED on pre-v0.13.2; GREEN with atomic-rename).
  - `testNoTempOrphanRemainsAfterSuccessfulOverwrite` — orphan cleanup invariant via `defer`.

**397/397 tests pass** (was 391 → +6 AtomicSaveTests).

### Compatibility

- **Public API unchanged** — `DocxWriter.write(_:to:)` signature identical; semantic guarantee strictly stronger.
- **Behavior change**: target file is no longer deleted as a separate step before write. Callers that observed the deletion gap (none known) would now see continuous file presence.
- **Cross-volume save**: `replaceItemAt` automatically falls back to copy+delete when temp and target are on different mount points. No-data-loss invariant preserved at copy granularity.

### Refs

- PsychQuant/che-word-mcp#36 — incident report and root-cause audit.

## [0.13.1] - 2026-04-23

### Fixed — rels overlay merge + relationship-driven image extraction (closes che-word-mcp#35)

v0.13.0 shipped `WordDocument.modifiedParts: Set<String>` + `DocxWriter` overlay-mode skip-when-not-dirty for typed parts (`document.xml`, `styles.xml`, `fontTable.xml`, `header*.xml`, `footer*.xml`, etc.) — but the **rels layer** still had two regressions on no-op round-trip of document fixtures:

**Root cause A** — `DocxReader.extractImages` was directory-driven: it walked `word/media/` and used `targetToId[targetPath] ?? "rId_\(fileName)"` as fallback when the lookup missed. The fallback produced ids like `rId_image1.png` which:
1. Violate the OOXML `rId[0-9]+` convention.
2. Made `hasNewTypedRelationships` return true on no-op load (the typed model's image.id wasn't in originalRels), forcing rels regeneration.

**Root cause B** — `writeDocumentRelationships` built rels **from the typed-model parts list only**. Original rels for parts the typed model doesn't manage (theme / webSettings / customXml / commentsExtensible / commentsIds / people) were silently dropped — which broke theme-font inheritance, comment author identity, watermark VML rendering toggle, and Word 2013+ comment thread metadata after any legitimate rels-changing edit (e.g., `addHeader`).

### Architecture

1. **`Sources/OOXMLSwift/IO/RelationshipsOverlay.swift`** (NEW) — Parallel to `ContentTypesOverlay` from v0.12.0. Parses original `word/_rels/document.xml.rels`; merges typed-model rels with preservation of unknown rel types:
   - Original rel of managed type AND id in typed → emit (typed authoritative on target).
   - Original rel of managed type AND id NOT in typed → drop (deletion).
   - Original rel of any other type → preserve verbatim.
   - Typed rel whose id NOT in original → append as new.

2. **`DocxWriter.writeDocumentRelationships`** — Refactored. Overlay mode dispatches through `RelationshipsOverlay.merge`; scratch mode (no source archive) preserves the pre-v0.13.1 output via new `serializeScratchRels` helper. Adds `typedManagedRelationshipTypes` constant listing the 12 type URLs the model owns.

3. **`DocxReader.extractImages`** — Rewritten **relationship-driven** (was directory-driven). Iterates `relationships.imageRelationships` (source of truth); tries multiple path normalizations (`media/X` / `../media/X` / `word/media/X`); skips orphan rels rather than forge ids. Removed the `"rId_\(fileName)"` fallback entirely.

### Tests

- `RelationshipsOverlayTests.testNoOpRoundTripPreservesDocumentRelsByteEqual` — proves rels file is byte-equal after no-op load+save on multi-header fixture (theme + people rels survive).
- `testAddHeaderPreservesUnknownRelsTypes` — proves addHeader-triggered legitimate rewrite still preserves theme + people rels via overlay merge.
- `testRelsNeverProducesNonNumericIds` — regex-based regression guard against `rId_xxx`-style forged ids in either path.

**391/391 tests pass** (was 388 → +3 RelationshipsOverlay coverage).

### Compatibility

- **Additive for typed callers**: `RelationshipsOverlay` is `internal`; no public API change.
- **Behaviour change**: in overlay mode `writeDocumentRelationships` no longer drops rels for unknown types. Callers that previously relied on the lossy regenerate behavior (e.g., wanted theme rel stripped) — there are no known such callers.
- **Scratch mode unchanged**: `create_document` paths emit the same rels as before.
- `extractImages` orphan media files (in `word/media/` but not referenced by any rel) are now skipped instead of being assigned forged ids.

## [0.13.0] - 2026-04-23

### Added — True byte-preservation via dirty tracking (closes che-word-mcp#23 round-2, #32, #33 contributing fixes)

This release completes the round-trip fidelity work started in v0.12.0. The
PreservedArchive infrastructure preserved unknown parts (theme, customXml,
glossary, etc.) but the writer still **unconditionally re-emitted** every
typed-managed part on every save — so a Reader-loaded document lost its
13 custom font declarations, 6 distinct headers (collapsed to "header1.xml"),
and 4 footers after a single no-op `save_document` round-trip even though no
typed mutation had occurred.

v0.13.0 introduces three architectural changes that make typed-managed parts
behave like unknown parts: skip-when-not-dirty.

1. **`WordDocument.modifiedParts: Set<String>`** — every mutating method
   inserts the corresponding OOXML part path (`"word/document.xml"`,
   `"word/header4.xml"`, `"word/styles.xml"`, etc.). `DocxReader.read()`
   clears the set as the final step, so freshly loaded documents start with
   `modifiedParts.isEmpty == true`. Public `markPartDirty(_:)` lets external
   consumers (e.g., `che-word-mcp` writing to `archiveTempDir/word/theme/theme1.xml`)
   join the dirty-tracking contract.

2. **`Header.originalFileName` / `Footer.originalFileName`** — the pre-v0.13.0
   `fileName` computed property collapsed all `.default` headers to
   `"header1.xml"` regardless of source archive paths, so 6-section <org> theses
   with `header1.xml`–`header6.xml` had every typed-model lookup hit the same
   file. Reader now populates `originalFileName` from each relationship's
   `Target` attribute; `fileName` returns `originalFileName ?? type-based-default`.

3. **`DocxWriter` overlay-mode skip-when-not-dirty** — every typed-part writer
   in overlay mode is gated by `modifiedParts.contains(<part path>)`. Scratch
   mode (no `archiveTempDir`) writes everything unconditionally — backward
   compatible with `create_document` callers. New helpers `hasNewTypedParts`
   and `hasNewTypedRelationships` ensure `[Content_Types].xml` and
   `word/_rels/document.xml.rels` are still re-emitted when the typed model
   added parts not declared in the source archive.

### Tests

- 4 `MarkDirtyCoverageTests` for the `Set<String>` foundation
- 38 `MarkDirtyCoverageTests` enumerating every WordDocument mutating method
- 8 `HeaderFooterOriginalFileNameTests` for the fileName preservation
- 3 `ReaderDirtyTrackingTests` for Reader instrumentation
- 2 `OverlaySkipWhenNotDirtyTests` proving no-op round-trip preserves typed
  parts byte-equal AND single-edit triggers selective re-emission only
- 6 `MultiHeaderFooterFixtureTests` building a 22-part .docx with 6 headers,
  4 footers, 13 fontTable entries, and 1 `<w15:person>` with full presenceInfo
  — proving end-to-end that editing one header preserves the other 5 byte-equal
  AND markPartDirty + direct write preserves all 13 fontTable entries

Total: 388 tests pass (was 327; +61 v0.13.0 contract coverage).

### Compatibility

- **Additive for typed callers**: `modifiedParts`, `markPartDirty(_:)`,
  `originalFileName` are new APIs. Existing callers compile unchanged.
- **Behaviour change in overlay mode**: writers SKIP for parts not in
  `modifiedParts`. Callers that previously relied on the writer regenerating
  `fontTable.xml` from a hardcoded 3-entry default on every save (which was
  the round-trip bug) will now see the original 13-entry fontTable preserved.
- **Scratch mode unchanged**: `create_document` paths (no source archive)
  emit every part as before.
- **`Header(id:paragraphs:type:)` and `Footer(id:paragraphs:type:...)` gain
  optional `originalFileName: String? = nil` parameter** — callers using
  positional arguments are unaffected.

## [0.12.2] - 2026-04-23

### Fixed — `WordDocument.nextRelationshipId` is now overlay-aware

`WordDocument.addHeader()`, `addFooter()`, and other typed-model add operations
allocate the new relationship's `rId` via `nextRelationshipId`. Previously this
used a naive counter (`headers.count + footers.count`) that would collide with
preserved original `_rels/document.xml.rels` entries in overlay mode (e.g.,
calling `addHeader` on a document with preserved `rId99` would naively return
`rId4`, but the writer's `RelationshipIdAllocator` would then upgrade it to
`rId100` — creating a typed/written rId mismatch).

`nextRelationshipId` now reads `archiveTempDir`'s original rels XML (when set)
and uses `RelationshipIdAllocator` to compute a collision-free rId. In scratch
mode (no archiveTempDir), behavior is unchanged.

### Compatibility

Behavior change only affects callers using overlay mode (Reader-loaded documents)
with Add CRUD tools. Scratch mode (`create_document` MCP path) returns the
same `rId4`, `rId5`, ... sequence as before.

## [0.12.1] - 2026-04-23

### Changed — Promote `WordDocument.archiveTempDir` to public read-only

Promotes the `archiveTempDir: URL?` accessor on `WordDocument` from
`internal` to `public` (read-only). Required by `che-word-mcp` v3.3.0
Phase 2A theme/header/footer CRUD tools, which need to read original OOXML
parts (`word/theme/theme1.xml`, `word/header*.xml`, `word/footer*.xml`)
directly from the preserved archive tempDir.

### Compatibility

Additive and non-breaking. The setter remains internal to `ooxml-swift`
(only `DocxReader` writes it via `preservedArchive`). External callers can
read the URL but cannot mutate the lifecycle outside of `WordDocument.close()`.

## [0.12.0] - 2026-04-23

### Changed — Preserve-by-default round-trip architecture (Phase 1 of `che-word-mcp-ooxml-roundtrip-fidelity`)

`DocxReader.read()` no longer deletes the source archive's unzip tempDir. The
tempDir is now retained on the returned `WordDocument` and released only when
the caller invokes the new `WordDocument.close()` method. `DocxWriter.write()`
detects the preserved tempDir and switches to **overlay mode**: typed-model
parts are overwritten directly into the preserved tempDir, then `ZipHelper.zip`
produces the destination `.docx`. All OOXML parts the typed model does NOT
manage (`word/theme/`, `word/webSettings.xml`, `word/people.xml`,
`word/commentsExtended.xml`, `word/commentsExtensible.xml`,
`word/commentsIds.xml`, `word/glossary/`, `word/customXml/`, etc.) survive
round-trip byte-for-byte.

Closes the lossy round-trip diagnosed in
[`PsychQuant/che-word-mcp#23`](https://github.com/PsychQuant/che-word-mcp/issues/23).
Unblocks the `OOXML parts CRUD completeness` milestone (#24-#31, 8 enhancement
issues) which all require round-trip fidelity to ship.

### Added — Public API

- **`WordDocument.close()`** (`Sources/OOXMLSwift/Models/Document.swift`) —
  new `public mutating func close()`. Releases the preserved archive tempDir;
  idempotent. Callers SHOULD invoke after the final `DocxWriter.write()` to
  free the tempDir; forgetting leaks the directory until process exit (macOS
  reclaims `/tmp` on reboot).

### Added — Internal helper types

- **`PreservedArchive`** (`Sources/OOXMLSwift/IO/PreservedArchive.swift`) —
  thin wrapper over the unzip tempDir URL with a `cleanup()` method. Used as
  internal storage for `WordDocument`'s preserved-archive lifecycle.
- **`RelationshipIdAllocator`** (`Sources/OOXMLSwift/IO/RelationshipIdAllocator.swift`) —
  scans the source's `_rels/document.xml.rels` plus typed-model rIds, returns
  collision-free `rId<N>` strings via `allocate()`. Replaces the prior naive
  counter (`headers.count + footers.count + ...`) at `DocxWriter.swift:238`
  that would collide with preserved original rIds in overlay mode.
- **`ContentTypesOverlay`** + **`PartDescriptor`** (`Sources/OOXMLSwift/IO/ContentTypesOverlay.swift`) —
  parses the source `[Content_Types].xml`, merges typed-part `<Override>`
  entries with preserved entries via the
  preserve-unknown-overrides + dedupe-typed-overrides + add-new-overrides
  algorithm. Supports explicit "deletion" semantics via `typedManagedPatterns`
  (PartName matches a managed pattern but is absent from typedParts → drop).

### Compatibility

**BREAKING-semantic, additive-API-only**:

- API additions are non-breaking — existing code compiles unchanged.
- **Lifecycle is new**: callers that read documents and discard them previously
  worked because `DocxReader` cleaned its tempDir before returning. Now the
  tempDir lives until `close()`; non-`close`-ing callers leak tempDirs that
  macOS eventually reclaims on reboot.
- **MCP server callers** (`che-word-mcp`) must wire `WordDocument.close()` into
  session lifecycle. See `che-word-mcp` v3.3.0 (Phase 2A of the same Spectra
  change) for the integration.

### Tests

15 new XCTest cases in `Tests/OOXMLSwiftTests/RoundTripFidelityTests.swift`:
- `WordDocument.close()` / `archiveTempDir` lifecycle (5)
- `RelationshipIdAllocator` collision avoidance + non-numeric handling (5)
- `ContentTypesOverlay` preserve / replace / add / drop scenarios (3)
- `DocxWriter` overlay round-trip preservation of unknown parts (theme1.xml +
  customXml) + ZIP entry-list equality + Content_Types Override-set equality
  (2)

Full suite **325/325 green** (was 310/310).

## [0.11.0] - 2026-04-23

### Added — `MathAccent` for accent decorators

Adds the OMML accent element `<m:acc>` (ECMA-376 Part 1 §22.1.2.1) so callers
emitting LaTeX-derived equations (`\hat{x}`, `\bar{x}`, `\tilde{x}`, `\dot{x}`,
`\overline{x}`) produce structurally correct OMML editable in MS Word's
native equation editor. Previously these accent macros had no first-class
`MathComponent` representation.

- **`MathAccent`** (`Sources/OOXMLSwift/Models/MathComponent.swift`) — new
  public struct conforming to `MathComponent`. Stored properties: `base:
  [MathComponent]` (math content under the accent) and `accentChar: String`
  (Unicode combining diacritic — typically `"\u{0302}"` circumflex,
  `"\u{0304}"` macron, `"\u{0303}"` tilde, `"\u{0307}"` dot above).
  `toOMML()` emits `<m:acc><m:accPr><m:chr m:val="<c>"/></m:accPr><m:e><base
  OMML></m:e></m:acc>` with XML escaping applied to `accentChar`.

- **`OMMLParser` accent dispatch** — adds `case "acc"` to the recognized-tag
  switch with a `parseMathAccent(_:)` helper. Previously `<m:acc>` subtrees
  were preserved as `UnknownMath`; now they round-trip as typed
  `MathAccent` values.

### Tests

4 new XCTest cases in `MathComponentTests` cover hat over single run, bar
over Greek letter, accent over composite SubSuperScript base, and accent
character requiring XML escape.

### Compatibility

Additive and non-breaking. Existing `<m:acc>` round-trips that returned
`UnknownMath` will now return `MathAccent` — callers pattern-matching with
`as? UnknownMath` should add a `MathAccent` arm.

## [0.10.0] - 2026-04-22

### Added — read-side parsers for fields and OMML

Closes the "write-side only" gap from v2.0.0 `FieldCode` and `MathComponent`. Three downstream `che-word-mcp` issues (#17 caption CRUD, #19 update_all_fields, #21 equation CRUD) all depend on these primitives.

- **`FieldParser`** (`Sources/OOXMLSwift/Parsing/FieldParser.swift`) — walks a `Paragraph`'s runs looking for `<w:fldChar>` field spans, parses `<w:instrText>` into typed `ParsedFieldValue` (cases: `.sequence`, `.styleRef`, `.reference`, `.unknown(instrText:)`). Each `ParsedField` carries `startRunIdx` / `endRunIdx` / `cachedResultRunIdx` so CRUD tools can locate specific runs to modify.

- **`OMMLParser`** (`Sources/OOXMLSwift/Parsing/OMMLParser.swift`) — parses `<m:oMath>` / `<m:oMathPara>` XML into a `[MathComponent]` tree. Recognizes 5 of the 9 core types (`MathRun`, `MathFraction`, `MathSubSuperScript`, `MathRadical`, `MathNary`); unrecognized subtrees preserved as `UnknownMath(rawXML:)` for round-trip safety. (Parsers for `MathDelimiter` / `MathFunction` / `MathLimit` / `MathMatrix` deferred; they still emit via `toOMML()` and round-trip through `UnknownMath`.)

- **`UnknownMath`** — new opaque `MathComponent` struct that preserves raw XML for round-tripping. Note: callers iterating `[MathComponent]` arrays may encounter this type — handle via `as?` cast.

- **`FieldCode.parse(instrText:)`** static method added via extension on `SequenceField`, `StyleRefField`, `ReferenceField`. Returns `Self?` (nil on non-match). `FieldParser` dispatches by trying each in turn. Unknown field types (e.g., `TIME`, `MERGEFIELD`) captured as `.unknown(instrText:)`.

- **`WordDocument.updateAllFields() -> [String: Int]`** — F9-equivalent SEQ counter recomputation across body + headers + footers + footnotes + endnotes. Non-SEQ fields preserved verbatim. Chapter-reset semantics: when a paragraph has `pStyle == "Heading N"`, SEQ fields with `resetLevel == N` restart their counters. Returns map of identifier → final count.

### Tests

40 new XCTest cases across `FieldCodeParseTests`, `FieldParserTests`, `OMMLParserTests`, `UpdateAllFieldsTests`. Full suite 306/306 green.

### Out of scope (follow-up)

- LaTeX parser for `insert_equation(latex:)` (Phase 3 deferred from word-mcp-insertion-primitives).
- IF / CalculationField / DateTimeField / DocumentInfoField / MergeField `parse(instrText:)` — `.unknown` fallback covers them for round-trip; add per-type parsers when CRUD tools target them.
- `MathDelimiter` / `MathFunction` / `MathLimit` / `MathMatrix` parsing — `UnknownMath` preserves round-trip; full parse added when CRUD tools target those shapes.

## [0.9.0] - 2026-04-22

### Added

- **`InsertLocation.afterText(String, instance: Int)` + `.beforeText(...)` cases** — insert paragraph/image relative to a body paragraph containing the given substring. Match is on flattened run text (cross-run safe). `instance` is 1-based to disambiguate when same phrase appears multiple times. Closes use case in [che-word-mcp#14](https://github.com/PsychQuant/che-word-mcp/issues/14) where every insert previously needed `search_text` + `insert_*` as 2 MCP calls.
- **`InsertLocationError.textNotFound(searchText:instance:)`** — new error case for text-anchor resolution failure.
- **`WordDocument.findBodyChildContainingText(_:nthInstance:)`** (private) — helper iterating body paragraphs and matching flattened text.

### Behavior note

Enum case addition technically changes the public surface. Callers that `switch` on `InsertLocation` exhaustively may emit a warning about missing cases. In practice all in-monorepo consumers use partial switches / pass-through, so no breaking impact observed during batch rebuild.

## [0.8.0] - 2026-04-22

### Breaking

- **`WordDocument.replaceText` signature change** — was `replaceText(find:with:all:) -> Int`; now `replaceText(find:with:options:) throws -> Int`. The old `all: Bool` parameter is removed (behavior now "always replaces all matches"). `ReplaceOptions` exposes `scope: ReplaceScope` (`.bodyAndTables` / `.all`), `regex: Bool`, `matchCase: Bool`. Throws `ReplaceError.invalidRegex` on bad regex pattern. Migration: `doc.replaceText(find:with:all: true)` → `try doc.replaceText(find:with:options: ReplaceOptions())`.
- **`MathEquation` deprecated** — `@available(*, deprecated)` annotation applied. The `toXML()` implementation still runs but produces flat `<m:r><m:t>` (not structured OMML). Replace with `MathComponent` AST; `MathEquation` will be removed in 1.0.

### Added

- **Text replacement engine (`TextReplacementEngine`)** — flatten-then-map algorithm. Cross-run matches now succeed (e.g. `"hello world"` spread across `["hello ", "", "world"]` runs). Replacement text inherits the start run's formatting. Non-text runs (fields, drawings) are preserved across splices. Supports `.all` scope (headers, footers, footnotes, endnotes) and regex mode with `$1..$N` backreferences. Closes cross-run-failure part of PsychQuant/che-word-mcp#7.
- **`Document.replaceText` scope `.all`** — when `options.scope == .all`, traversal covers body, table cells, headers, footers, footnotes, endnotes.
- **Math AST (`MathComponent` protocol + 9 types)** — `MathRun`, `MathFraction`, `MathSubSuperScript`, `MathRadical`, `MathNary` (∑/∫/∏/∬/∮/⋃/⋂), `MathDelimiter`, `MathFunction`, `MathLimit`, `MathMatrix`. Each emits structurally correct OMML via `toOMML()`. Replaces the flat `MathEquation.toXML()` string-substitution path. Refs PsychQuant/che-word-mcp#6.
- **`StyleRefField`** conforming to `FieldCode` — produces `STYLEREF <level>[ \s][ \l]` field XML. For caption chapter-number prefixes. Refs PsychQuant/che-word-mcp#9.
- **`ImageDimensions.detect(path:)`** — reads PNG IHDR and JPEG SOFn headers, returns `(widthPx, heightPx, aspectRatio)`. Throws `ImageDimensionsError.unsupportedFormat` for non-PNG/JPEG extensions. Used for auto-aspect image insertion. Refs PsychQuant/che-word-mcp#8.
- **`InsertLocation` enum** — four cases: `.paragraphIndex(Int)`, `.afterImageId(String)`, `.afterTableIndex(Int)`, `.intoTableCell(tableIndex:row:col:)`. Extends `WordDocument` with `insertParagraph(_:at: InsertLocation)` and `insertImage(path:widthPx:heightPx:at: InsertLocation, ...)` overloads. Throws `InsertLocationError` on invalid anchor. Refs PsychQuant/che-word-mcp#8 #9.
- **`FieldCode.toFieldXML()` is now public** — enables external modules (e.g. che-word-mcp) to emit field XML inline via rawXML-bearing runs.

### Changed

- `nextImageRelationshipId` visibility bumped from `private` to `internal` so the `InsertLocation` extension can reuse the id allocator.

## [0.6.1] - 2026-04-16

### Fixed

- **Table-cell revisions now carry distinct location info** — `Revision` gains 3 optional `Int?` fields: `tableRow`, `tableColumn`, `cellParagraphIndex`. Previously all revisions in a table shared the same `paragraphIndex` (the table's body position), making it impossible to distinguish which cell they belonged to. Closes [PsychQuant/ooxml-swift#2](https://github.com/PsychQuant/ooxml-swift/issues/2).

## [0.6.0] - 2026-04-16

### Added

- **Container reading** — `DocxReader.read(from:)` now parses `word/header*.xml`, `word/footer*.xml`, `word/footnotes.xml`, and `word/endnotes.xml`. These were previously write-only in the model; now `document.headers`, `document.footers`, `document.footnotes`, `document.endnotes` are populated on the read path with full paragraph structure (including revisions and comments).
- **`RevisionSource` enum** — new public type: `.body`, `.header(id:)`, `.footer(id:)`, `.footnote(id:)`, `.endnote(id:)`. Every `Revision` now carries a `source` field (default `.body`).
- **`Revision.previousFormatDescription: String?`** — human-readable summary of prior formatting for `.formatChange` and `.paragraphChange` revisions (e.g., `"bold, italic, 12pt Times New Roman"`). Complements the existing structured `previousFormat: RunProperties?`.
- **`WordDocument.getRevisionsFull() -> [Revision]`** — additive API returning all revisions (body + containers) with `source` and `previousFormatDescription`. Mirrors `getCommentsFull()` pattern.
- **`Footnote.paragraphs` / `Endnote.paragraphs`** — new `[Paragraph]` property on both model types, populated by the reader with rich paragraph structure.

### Fixed

- **Nested `rPrChange` / `pPrChange` revisions** — `parseParagraph` now descends into `<w:rPr>` and `<w:pPr>` to detect `<w:rPrChange>` (run formatting change) and `<w:pPrChange>` (paragraph property change), emitting `Revision(type: .formatChange)` and `Revision(type: .paragraphChange)` respectively. Previously these nested change-tracking elements were invisible. Closes Part B of [PsychQuant/ooxml-swift#1](https://github.com/PsychQuant/ooxml-swift/issues/1).
- **Container revision aggregation** — revision aggregation step now walks headers, footers, footnotes, and endnotes after body paragraphs, assigning the correct `RevisionSource` to each. Closes Part C of [PsychQuant/ooxml-swift#1](https://github.com/PsychQuant/ooxml-swift/issues/1).
- **Footnote/endnote separator filtering** — uses `w:type` attribute (not numeric ID) to skip separator and continuation-separator entries, which is robust against ID numbering variations across Word versions.

### Changed

- **`getRevisions()` tuple API** — now filters to `source == .body` only, preserving backward compatibility. Callers that want container revisions should use `getRevisionsFull()`.

### Notes

- `RevisionType.formatting` (`.rPrChange2`) is retained in the enum but not emitted by the parser — awaiting real-world evidence of `<w:rPrChange2>` in OOXML output.
- Spectra change: [`PsychQuant/macdoc:openspec/changes/docx-reader-nested-revisions-and-containers`](https://github.com/PsychQuant/macdoc/tree/main/openspec/changes/docx-reader-nested-revisions-and-containers)
- **Fully closes [PsychQuant/ooxml-swift#1](https://github.com/PsychQuant/ooxml-swift/issues/1)** (all 4 parts: A/B/C/D across v0.5.7 and v0.6.0).

## [0.5.7] - 2026-04-16

### Fixed

- **`DocxReader.parseParagraph` now parses `w:moveFrom` and `w:moveTo` revisions** — previously these two `RevisionType` cases were silently dropped at the top-level paragraph switch, even though the `Revision` model had always declared them. Any document using Word's tracked move feature reported 0 move revisions, undercounting total revisions accordingly. Closes Part A of [PsychQuant/ooxml-swift#1](https://github.com/PsychQuant/ooxml-swift/issues/1).
  - `w:moveFrom` mirrors `w:del`: extract nested `<w:r>` text, emit a `Revision` with `type == .moveFrom` and the moved-out text in `originalText`.
  - `w:moveTo` mirrors `w:ins`: extract nested `<w:r>` text, emit a `Revision` with `type == .moveTo` and the moved-in text in `newText`.
  - Both preserve the `w:id` attribute, so callers can correlate a moveFrom/moveTo pair sharing the same id.

### Added

- **`DocxReader.debugLoggingEnabled: Bool = false`** — opt-in static flag. When set to `true`, the parser writes one line to stderr for each direct child of `<w:p>` whose local name is not one of the recognized cases. Intended for development and test-time surfacing of parser coverage gaps. Zero runtime cost when `false` (guard evaluated before any string formatting). Closes Part D of [PsychQuant/ooxml-swift#1](https://github.com/PsychQuant/ooxml-swift/issues/1).
- **`DocxReader.parseParagraph` is now `internal static`** (was `private static`) — enables unit tests in the `OOXMLSwiftTests` target to exercise the parser directly with hand-constructed `XMLElement` instances via `@testable import`. No new public API surface.

### Notes

- Parts B and C of `ooxml-swift#1` remain open (nested `rPrChange`/`pPrChange` in property parsers + container iteration for headers/footers/footnotes/endnotes). They will ship as a follow-up change with additional API surface including a new `Revision.source` field.
- Spectra change: [`PsychQuant/macdoc:openspec/changes/docx-reader-top-level-revisions`](https://github.com/PsychQuant/macdoc/tree/main/openspec/changes/docx-reader-top-level-revisions)

## [0.5.6] - 2026-04-15

### Added

- `WordDocument.getCommentsFull() -> [Comment]` — returns the complete `Comment` struct for every comment in the document, exposing `parentId` (reply threading), `paraId`, `done`, and `initials`. Companion to the existing `getComments()` tuple API.

### Notes

- `getCommentsFull` is purely additive. The existing `getComments()` tuple API is unchanged.
- Motivation: the prior tuple-returning `getComments()` dropped `parentId`, forcing downstream consumers (e.g., manuscript review threading tools in che-word-mcp) to either lose reply structure or re-parse `comments.xml` manually. `getCommentsFull` provides the full struct without breaking existing callers.
- Spectra change: [`PsychQuant/macdoc:openspec/changes/manuscript-review-markdown-export`](https://github.com/PsychQuant/macdoc/tree/main/openspec/changes/manuscript-review-markdown-export)
