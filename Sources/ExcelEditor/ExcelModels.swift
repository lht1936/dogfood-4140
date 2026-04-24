import Foundation

struct Cell {
    var reference: String
    var row: Int
    var column: Int
    var value: String?
    var dataType: String?
    
    init(reference: String, row: Int, column: Int, value: String? = nil, dataType: String? = nil) {
        self.reference = reference
        self.row = row
        self.column = column
        self.value = value
        self.dataType = dataType
    }
}

struct Worksheet {
    var name: String
    var rid: String
    var cells: [String: Cell] = [:]
    var maxRow: Int = 0
    var maxColumn: Int = 0
    var sharedStrings: [String] = []
    
    init(name: String, rid: String) {
        self.name = name
        self.rid = rid
    }
    
    func getCell(row: Int, column: Int) -> Cell? {
        let ref = cellReference(forRow: row, column: column)
        return cells[ref]
    }
    
    mutating func setCell(row: Int, column: Int, value: String?) {
        let ref = cellReference(forRow: row, column: column)
        if var cell = cells[ref] {
            cell.value = value
            cells[ref] = cell
        } else {
            let cell = Cell(reference: ref, row: row, column: column, value: value)
            cells[ref] = cell
        }
        
        if row > maxRow {
            maxRow = row
        }
        if column > maxColumn {
            maxColumn = column
        }
    }
    
    private func cellReference(forRow row: Int, column: Int) -> String {
        var columnLetters = ""
        var col = column
        while col > 0 {
            col -= 1
            let asciiValue = 65 + col % 26
            if let scalar = UnicodeScalar(asciiValue) {
                let letter = String(scalar)
                columnLetters = letter + columnLetters
            }
            col /= 26
        }
        return "\(columnLetters)\(row)"
    }
}

struct Workbook {
    var worksheets: [Worksheet] = []
    var sharedStrings: [String] = []
    
    init() {}
}
