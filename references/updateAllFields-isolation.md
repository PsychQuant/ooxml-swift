# `updateAllFields(isolatePerContainer:)` 的計數範圍

```swift
@discardableResult
public mutating func updateAllFields(isolatePerContainer: Bool = false) -> [String: Int]
```

實作在 `Sources/OOXMLSwift/Models/WordDocument+UpdateAllFields.swift`。計數範圍與 `\s N` 重設的兩張對照表，測試見 `Tests/OOXMLSwiftTests/UpdateAllFieldsIsolationSemanticsTests.swift` 與 `UpdateAllFieldsCounterIsolationTests.swift`；表格裡的 SEQ 與標題見 `Issue94UpdateAllFieldsContainerCoverageTests.swift`。超連結、`w:fldSimple`、`mc:AlternateContent` 與行內內容控制項裡的 SEQ 見 `Issue26UpdateFieldsInContainersTests.swift`（#26）。`Heading1` 不會被認成標題，是讀程式碼得到的，沒有測試。

## 它做什麼

重算文件裡 SEQ 欄位的快取結果（相當於 Word 的 F9，但只處理 SEQ）。其他欄位（PAGE、REF、DATE、IF…）原樣保留。

走訪順序固定：本文 → 每個頁首 → 每個頁尾 → 所有註腳 → 所有章節附註。表格儲存格、巢狀表格、區塊層內容控制項裡的段落都會走到。段落自己的 run 裡的 SEQ 欄位，以及包在超連結、`w:fldSimple`、`mc:AlternateContent` 的 fallback、行內內容控制項裡的，都依文件順序計數並更新（#26）；`mc:AlternateContent` 只算一次。

## 「容器」怎麼分

| 容器 | 隔離單位 | 對應的 part |
|------|----------|-------------|
| 本文 | 整個本文 | `word/document.xml` |
| 頁首 | **每個** `Header` 各自一個 | `word/header*.xml` |
| 頁尾 | **每個** `Footer` 各自一個 | `word/footer*.xml` |
| 註腳 | **所有**註腳合為一個 | `word/footnotes.xml` |
| 章節附註 | **所有**章節附註合為一個 | `word/endnotes.xml` |

頁首、頁尾每個都是獨立的檔案，所以各算各的。註腳與章節附註各自只有一個檔案，所以整組當成一個容器。

## 兩種模式

| | `isolatePerContainer: false`（預設） | `isolatePerContainer: true` |
|---|---|---|
| 計數器 | 全文件共用一組，依走訪順序一路累加 | 每個容器各自從 0 開始 |
| 本文有 2 個 `SEQ Figure`，之後某個頁首有 1 個 | 頁首那個是 3 | 頁首那個是 1 |
| 兩個頁首各有 1 個 `SEQ Figure` | 接續前面的數字，例如 3、4 | 1、1 |
| 兩則註腳各有 1 個 `SEQ Figure` | 接續前面的數字 | 1、2（註腳整組共用） |
| 回傳值 | 走完**最後一個容器**之後，每個識別字的最終數字 | **只有本文**的最終數字 |
| 只出現在容器裡的識別字 | 會出現在回傳值 | 不會出現在回傳值 |

隔離模式下，各容器自己的最終數字不在回傳值裡。要知道某個頁首算到幾，請讀那個頁首裡 SEQ 欄位的快取結果。

### 什麼時候傳 `true`

- 頁首、頁尾、註腳裡的編號和本文無關，各自要從 1 開始時，傳 `true`。
- 預設的 `false` 是為了相容舊版行為：所有容器共用一組計數器。每個識別字只出現在一個容器（或只出現在本文），而且那個容器裡的 SEQ 沒有帶 `\s N` 時，兩種模式寫進欄位的數字相同。回傳值只在識別字出現在本文以外的容器時才不同（見上表）；只出現在本文的識別字，兩種模式回傳的數字也相同。

## 標題重設（`\s N`）

SEQ 欄位帶 `\s N` 時，遇到新的第 N 層標題就從 1 重新算。

- 只有**本文最上層**的段落會被算成標題。判斷的依據是段落的 `w:pStyle` 值：開頭是 `Heading `（含一個空白）、後面接整數，例如 `Heading 1`。Word 內建標題樣式的 style id 是沒有空白的 `Heading1`，這種寫法目前**不會**被認成標題，也就不會觸發 `\s N` 的重設。表格、內容控制項、頁首、頁尾、註腳、章節附註裡的標題，在兩種模式下都**不會**觸發重設。
- 判斷方式：每個識別字記住「上次重設時，第 N 層標題出現過幾次」。目前的次數和記住的不同，就重設。

| | `false`（預設） | `true` |
|---|---|---|
| 容器看到的標題次數 | 本文**走完之後**的次數 | 一律是 0（看不到本文的標題） |
| 容器裡帶 `\s 1` 的 SEQ | 接續本文最後一章的數字，不會被誤重設。例如本文最後一章停在 1，兩則註腳是 2、3 | 從 1 開始，在同一個容器內一路累加 |
| 容器裡自己的標題 | 不算 | 不算 |

預設模式有一個要留意的情況：某個識別字在本文最後一章**沒有出現過**時，它記住的次數會比本文走完之後的次數少，容器裡第一個帶 `\s N` 的該識別字會重設成 1。

## 哪些 part 會被標成已修改

只有快取結果**真的被改寫**的 part 才會被標成已修改。數字本來就正確的頁首、頁尾不會被重寫，這是為了不讓頁首裡的浮水印、圖形等內容因為不必要的重新序列化而受影響（PsychQuant/che-word-mcp#42）。同一份文件連續呼叫兩次，第二次不會標任何 part。

## 實作上的備註

- 走訪函式 `walkAndProcessBodyChildForFields` 的 `currentHeadingCount` 參數是 `inout`，但只有 `isTopLevel: true`（本文最上層）時才會寫入。所有容器的走訪都傳 `isTopLevel: false`，那個字典在容器端只是唯讀的比較基準（#49）。
- 註腳、章節附註的比較基準和計數器一樣，整組宣告一次；頁首、頁尾則是每個實例各宣告一次（#50）。
