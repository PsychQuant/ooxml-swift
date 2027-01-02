/// Shared recursive traversal for `BodyChild` trees.
///
/// The visitor makes recursion policy explicit at the call site: table cells,
/// nested tables, and block-level content controls can be enabled or skipped
/// independently. This is intentionally small so existing ad-hoc walkers can
/// migrate one at a time without changing their mutation semantics (#28).
///
/// The callbacks take `inout` values so one visitor type can serve both
/// overloads of `BodyChildWalker.walk`. Whether a change is kept depends on
/// the overload: `walk(&children, …)` writes it back, `walk(children, …)`
/// hands the visitor copies and drops it.
protocol BodyChildVisitor {
    associatedtype State

    var initialState: State { get }
    var recursesIntoTableCells: Bool { get }
    var recursesIntoNestedTables: Bool { get }
    var recursesIntoContentControls: Bool { get }

    mutating func visitParagraph(_ paragraph: inout Paragraph, state: inout State)
    /// Called for a body-level table when `recursesIntoTableCells` is false,
    /// and for a table inside a cell when `recursesIntoNestedTables` is false.
    mutating func visitSkippedTable(_ table: inout Table, state: inout State)
    /// Called for the children that never contain a paragraph: bookmark
    /// markers and raw block elements. A content control skipped by
    /// `recursesIntoContentControls` is not reported.
    mutating func visitSkippedBodyChild(_ child: inout BodyChild, state: inout State)
}

extension BodyChildVisitor {
    var recursesIntoTableCells: Bool { true }
    var recursesIntoNestedTables: Bool { true }
    var recursesIntoContentControls: Bool { true }

    mutating func visitSkippedTable(_ table: inout Table, state: inout State) {}
    mutating func visitSkippedBodyChild(_ child: inout BodyChild, state: inout State) {}
}

/// Walks `BodyChild` trees in document order; inside a cell, all paragraphs
/// first and then the nested tables, like the walkers it replaces.
///
/// `Table.rows`, `TableRow.cells`, `TableCell.paragraphs` and
/// `TableCell.nestedTables` are computed get/set properties. Indexing through
/// them (`table.rows[r].cells[c].paragraphs[p]` as an `inout` argument) copies
/// the whole rows array on every access, which makes a walk quadratic in rows.
/// So the read-only walk only iterates values, and the mutating walk takes
/// each array into a local once and writes it back once.
enum BodyChildWalker {

    // MARK: - Read-only

    /// Visits `children` without changing them. Linear in the number of rows,
    /// cells and paragraphs; `DocxReader` runs this on every read.
    @discardableResult
    static func walk<V: BodyChildVisitor>(
        _ children: [BodyChild],
        visitor: inout V
    ) -> V.State {
        var state = visitor.initialState
        read(children, visitor: &visitor, state: &state)
        return state
    }

    // A debug build keeps every local on the stack for the whole call, on every
    // open nesting level (#153, #195). So the recursive functions in this file
    // leave the `Paragraph` locals to `@inline(never)` helpers that never
    // recurse.

    private static func read<V: BodyChildVisitor>(
        _ children: [BodyChild],
        visitor: inout V,
        state: inout V.State
    ) {
        for child in children {
            switch child {
            case .table(let table) where visitor.recursesIntoTableCells:
                readTable(table, visitor: &visitor, state: &state)
            case .contentControl(_, let inner):
                if visitor.recursesIntoContentControls {
                    read(inner, visitor: &visitor, state: &state)
                }
            case .paragraph, .table, .bookmarkMarker, .rawBlockElement:
                readLeaf(child, visitor: &visitor, state: &state)
            }
        }
    }

    private static func readTable<V: BodyChildVisitor>(
        _ table: Table,
        visitor: inout V,
        state: inout V.State
    ) {
        for row in table.rows {
            for cell in row.cells {
                if cell.hasRawBlocks {
                    readBlocks(of: cell, visitor: &visitor, state: &state)
                } else {
                    readParagraphs(cell.paragraphs, visitor: &visitor, state: &state)
                }
                for nested in cell.nestedTables {
                    if visitor.recursesIntoNestedTables {
                        readTable(nested, visitor: &visitor, state: &state)
                    } else {
                        readLeaf(.table(nested), visitor: &visitor, state: &state)
                    }
                }
            }
        }
    }

    @inline(never)
    private static func readParagraphs<V: BodyChildVisitor>(
        _ paragraphs: [Paragraph],
        visitor: inout V,
        state: inout V.State
    ) {
        for var paragraph in paragraphs {
            visitor.visitParagraph(&paragraph, state: &state)
        }
    }

    /// The paragraphs and raw blocks of a cell, in document order.
    @inline(never)
    private static func readBlocks<V: BodyChildVisitor>(
        of cell: TableCell,
        visitor: inout V,
        state: inout V.State
    ) {
        for block in cell.orderedBlocks {
            if case .table = block { continue }
            readLeaf(block, visitor: &visitor, state: &state)
        }
    }

    @inline(never)
    private static func readLeaf<V: BodyChildVisitor>(
        _ child: BodyChild,
        visitor: inout V,
        state: inout V.State
    ) {
        var copy = child
        walkLeaf(&copy, visitor: &visitor, state: &state)
    }

    // MARK: - Mutating

    /// Visits `children` and writes the visitor's changes back.
    @discardableResult
    static func walk<V: BodyChildVisitor>(
        _ children: inout [BodyChild],
        visitor: inout V
    ) -> V.State {
        var state = visitor.initialState
        walk(&children, visitor: &visitor, state: &state)
        return state
    }

    static func walk<V: BodyChildVisitor>(
        _ children: inout [BodyChild],
        visitor: inout V,
        state: inout V.State
    ) {
        for index in children.indices {
            walk(&children[index], visitor: &visitor, state: &state)
        }
    }

    private static func walk<V: BodyChildVisitor>(
        _ child: inout BodyChild,
        visitor: inout V,
        state: inout V.State
    ) {
        switch child {
        case .table(var table) where visitor.recursesIntoTableCells:
            walkTable(&table, visitor: &visitor, state: &state)
            child = .table(table)
        case .contentControl(let control, var inner):
            if visitor.recursesIntoContentControls {
                walk(&inner, visitor: &visitor, state: &state)
                child = .contentControl(control, children: inner)
            }
        case .paragraph, .table, .bookmarkMarker, .rawBlockElement:
            walkLeaf(&child, visitor: &visitor, state: &state)
        }
    }

    /// A child the walk does not enter.
    @inline(never)
    private static func walkLeaf<V: BodyChildVisitor>(
        _ child: inout BodyChild,
        visitor: inout V,
        state: inout V.State
    ) {
        switch child {
        case .paragraph(var paragraph):
            visitor.visitParagraph(&paragraph, state: &state)
            child = .paragraph(paragraph)
        case .table(var table):
            visitor.visitSkippedTable(&table, state: &state)
            child = .table(table)
        case .contentControl:
            break
        case .bookmarkMarker, .rawBlockElement:
            visitor.visitSkippedBodyChild(&child, state: &state)
        }
    }

    private static func walkTable<V: BodyChildVisitor>(
        _ table: inout Table,
        visitor: inout V,
        state: inout V.State
    ) {
        var rows = table.rows
        for rowIndex in rows.indices {
            var cells = rows[rowIndex].cells
            for cellIndex in cells.indices {
                walkParagraphs(of: &cells[cellIndex], visitor: &visitor, state: &state)
                walkNestedTables(of: &cells[cellIndex], visitor: &visitor, state: &state)
            }
            rows[rowIndex].cells = cells
        }
        table.rows = rows
    }

    /// The array goes back with the same count, so the cell keeps its recorded
    /// block order (#248). Emptying `cell.paragraphs` first to save the array
    /// copy would drop that record.
    private static func walkParagraphs<V: BodyChildVisitor>(
        of cell: inout TableCell,
        visitor: inout V,
        state: inout V.State
    ) {
        var paragraphs = cell.paragraphs
        for index in paragraphs.indices {
            visitor.visitParagraph(&paragraphs[index], state: &state)
        }
        cell.paragraphs = paragraphs
    }

    /// Same write-back rule as `walkParagraphs(of:visitor:state:)`.
    private static func walkNestedTables<V: BodyChildVisitor>(
        of cell: inout TableCell,
        visitor: inout V,
        state: inout V.State
    ) {
        var nestedTables = cell.nestedTables
        guard !nestedTables.isEmpty else { return }
        for index in nestedTables.indices {
            if visitor.recursesIntoNestedTables {
                walkTable(&nestedTables[index], visitor: &visitor, state: &state)
            } else {
                visitor.visitSkippedTable(&nestedTables[index], state: &state)
            }
        }
        cell.nestedTables = nestedTables
    }
}
