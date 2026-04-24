import AppKit
import UniformTypeIdentifiers

class ViewController: NSViewController {
    var workbook: Workbook?
    var currentWorksheet: Worksheet?
    var currentFileURL: URL?
    var isDocumentEdited: Bool = false
    
    var tableView: NSTableView!
    var scrollView: NSScrollView!
    var tabView: NSTabView!
    var toolbar: NSToolbar!
    
    private var rowCount: Int = 100
    private var columnCount: Int = 26
    private let defaultRowCount = 100
    private let defaultColumnCount = 26
    
    override func loadView() {
        view = NSView(frame: NSRect(x: 0, y: 0, width: 1000, height: 700))
        view.wantsLayer = true
        view.layer?.backgroundColor = NSColor.windowBackgroundColor.cgColor
        
        setupUI()
    }
    
    private func setupUI() {
        scrollView = NSScrollView(frame: view.bounds)
        scrollView.autoresizingMask = [.width, .height]
        scrollView.hasVerticalScroller = true
        scrollView.hasHorizontalScroller = true
        scrollView.borderType = .noBorder
        
        tableView = NSTableView(frame: scrollView.bounds)
        tableView.autoresizingMask = [.width, .height]
        tableView.delegate = self
        tableView.dataSource = self
        tableView.allowsColumnSelection = true
        tableView.allowsMultipleSelection = true
        tableView.columnAutoresizingStyle = .uniformColumnAutoresizingStyle
        tableView.usesAlternatingRowBackgroundColors = true
        tableView.gridStyleMask = [.solidHorizontalGridLineMask, .solidVerticalGridLineMask]
        tableView.intercellSpacing = NSSize(width: 1, height: 1)
        
        setupTableColumns()
        
        scrollView.documentView = tableView
        view.addSubview(scrollView)
    }
    
    private func setupTableColumns() {
        for column in tableView.tableColumns {
            tableView.removeTableColumn(column)
        }
        
        let rowHeaderColumn = NSTableColumn(identifier: NSUserInterfaceItemIdentifier("RowHeader"))
        rowHeaderColumn.title = ""
        rowHeaderColumn.width = 50
        rowHeaderColumn.minWidth = 40
        rowHeaderColumn.maxWidth = 60
        rowHeaderColumn.isEditable = false
        tableView.addTableColumn(rowHeaderColumn)
        
        for col in 1...columnCount {
            let columnIdentifier = NSUserInterfaceItemIdentifier("Column\(col)")
            let tableColumn = NSTableColumn(identifier: columnIdentifier)
            tableColumn.title = columnLetter(for: col)
            tableColumn.width = 100
            tableColumn.minWidth = 50
            tableColumn.maxWidth = 300
            tableColumn.isEditable = true
            tableView.addTableColumn(tableColumn)
        }
    }
    
    private func columnLetter(for column: Int) -> String {
        var result = ""
        var col = column
        while col > 0 {
            col -= 1
            let asciiValue = 65 + col % 26
            if let scalar = UnicodeScalar(asciiValue) {
                let letter = String(scalar)
                result = letter + result
            }
            col /= 26
        }
        return result
    }
    
    @objc func openFile() {
        let openPanel = NSOpenPanel()
        openPanel.canChooseFiles = true
        openPanel.canChooseDirectories = false
        openPanel.allowsMultipleSelection = false
        
        if #available(macOS 11.0, *) {
            let xlsxType = UTType(filenameExtension: "xlsx")
            let xlsType = UTType(filenameExtension: "xls")
            openPanel.allowedContentTypes = [xlsxType, xlsType].compactMap { $0 }
        } else {
            openPanel.allowedFileTypes = ["xlsx", "xls"]
        }
        
        if openPanel.runModal() == .OK, let url = openPanel.url {
            loadExcelFile(from: url)
        }
    }
    
    private func loadExcelFile(from url: URL) {
        do {
            workbook = try ExcelReader.readWorkbook(from: url)
            currentFileURL = url
            currentWorksheet = workbook?.worksheets.first
            isDocumentEdited = false
            
            if let worksheet = currentWorksheet {
                rowCount = max(worksheet.maxRow, defaultRowCount)
                columnCount = max(worksheet.maxColumn, defaultColumnCount)
            } else {
                rowCount = defaultRowCount
                columnCount = defaultColumnCount
            }
            
            setupTableColumns()
            tableView.reloadData()
            
            updateWindowTitle()
            
            showAlert(title: "成功", message: "文件已成功打开: \(url.lastPathComponent)")
        } catch {
            showAlert(title: "错误", message: "无法打开文件: \(error.localizedDescription)")
        }
    }
    
    @objc func saveFile() {
        if let url = currentFileURL {
            saveWorkbook(to: url)
        } else {
            saveFileAs()
        }
    }
    
    @objc func saveFileAs() {
        let savePanel = NSSavePanel()
        savePanel.canCreateDirectories = true
        
        if #available(macOS 11.0, *) {
            if let xlsxType = UTType(filenameExtension: "xlsx") {
                savePanel.allowedContentTypes = [xlsxType]
            }
        } else {
            savePanel.allowedFileTypes = ["xlsx"]
        }
        
        savePanel.nameFieldStringValue = currentFileURL?.lastPathComponent ?? "Untitled.xlsx"
        
        if savePanel.runModal() == .OK, let url = savePanel.url {
            saveWorkbook(to: url)
        }
    }
    
    private func saveWorkbook(to url: URL) {
        guard var workbookToSave = workbook else {
            let newWorkbook = Workbook()
            var worksheet = Worksheet(name: "Sheet1", rid: "rId1")
            
            for row in 1...rowCount {
                for col in 1...columnCount {
                    if let value = getCellValue(row: row, column: col), !value.isEmpty {
                        worksheet.setCell(row: row, column: col, value: value)
                    }
                }
            }
            
            if worksheet.maxRow > 0 || worksheet.maxColumn > 0 {
                var finalWorkbook = Workbook()
                finalWorkbook.worksheets.append(worksheet)
                
                do {
                    try ExcelWriter.writeWorkbook(finalWorkbook, to: url, from: currentFileURL)
                    currentFileURL = url
                    self.workbook = finalWorkbook
                    currentWorksheet = finalWorkbook.worksheets.first
                    isDocumentEdited = false
                    updateWindowTitle()
                    showAlert(title: "成功", message: "文件已保存: \(url.lastPathComponent)")
                } catch {
                    showAlert(title: "错误", message: "无法保存文件: \(error.localizedDescription)")
                }
            } else {
                showAlert(title: "提示", message: "没有数据可保存")
            }
            return
        }
        
        if var worksheet = currentWorksheet {
            for row in 1...rowCount {
                for col in 1...columnCount {
                    if let value = getCellValue(row: row, column: col) {
                        worksheet.setCell(row: row, column: col, value: value)
                    }
                }
            }
            
            if let index = workbookToSave.worksheets.firstIndex(where: { $0.name == worksheet.name }) {
                workbookToSave.worksheets[index] = worksheet
            }
        }
        
        do {
            try ExcelWriter.writeWorkbook(workbookToSave, to: url, from: currentFileURL)
            currentFileURL = url
            workbook = workbookToSave
            currentWorksheet = workbook?.worksheets.first
            isDocumentEdited = false
            updateWindowTitle()
            showAlert(title: "成功", message: "文件已保存: \(url.lastPathComponent)")
        } catch {
            showAlert(title: "错误", message: "无法保存文件: \(error.localizedDescription)")
        }
    }
    
    private func getCellValue(row: Int, column: Int) -> String? {
        if let cellView = tableView.view(atColumn: column - 1, row: row - 1, makeIfNecessary: false) as? NSTableCellView,
           let textField = cellView.textField {
            return textField.stringValue.isEmpty ? nil : textField.stringValue
        }
        return currentWorksheet?.getCell(row: row, column: column)?.value
    }
    
    private func updateWindowTitle() {
        if let window = view.window {
            if let url = currentFileURL {
                window.title = "\(url.lastPathComponent)\(isDocumentEdited ? " (已编辑)" : "")"
            } else {
                window.title = "Excel Editor\(isDocumentEdited ? " (已编辑)" : "")"
            }
            window.isDocumentEdited = isDocumentEdited
        }
    }
    
    private func showAlert(title: String, message: String) {
        let alert = NSAlert()
        alert.messageText = title
        alert.informativeText = message
        alert.alertStyle = .informational
        alert.addButton(withTitle: "确定")
        alert.runModal()
    }
}

extension ViewController: NSTableViewDataSource, NSTableViewDelegate {
    func numberOfRows(in tableView: NSTableView) -> Int {
        return rowCount
    }
    
    func tableView(_ tableView: NSTableView, viewFor tableColumn: NSTableColumn, row: Int) -> NSView? {
        let cellIdentifier = tableColumn.identifier
        
        if cellIdentifier.rawValue == "RowHeader" {
            let cellView = NSTableCellView()
            cellView.wantsLayer = true
            cellView.layer?.backgroundColor = NSColor.controlBackgroundColor.cgColor
            
            let textField = NSTextField(labelWithString: "\(row + 1)")
            textField.frame = cellView.bounds
            textField.autoresizingMask = [.width, .height]
            textField.alignment = .center
            textField.font = NSFont.systemFont(ofSize: 12, weight: .medium)
            textField.textColor = NSColor.secondaryLabelColor
            cellView.addSubview(textField)
            
            return cellView
        }
        
        let cellView = tableView.makeView(withIdentifier: cellIdentifier, owner: self) as? NSTableCellView ?? NSTableCellView()
        cellView.identifier = cellIdentifier
        
        let textField: NSTextField
        if let existingTextField = cellView.textField {
            textField = existingTextField
        } else {
            textField = NSTextField(frame: cellView.bounds)
            textField.autoresizingMask = [.width, .height]
            textField.isBordered = false
            textField.drawsBackground = false
            textField.font = NSFont.systemFont(ofSize: 13)
            textField.delegate = self
            textField.tag = row
            cellView.textField = textField
            cellView.addSubview(textField)
        }
        
        let columnIndex = tableView.tableColumns.firstIndex(of: tableColumn) ?? 0
        let actualColumn = columnIndex + 1
        
        let value = currentWorksheet?.getCell(row: row + 1, column: actualColumn)?.value ?? ""
        textField.stringValue = value
        textField.tag = row
        
        return cellView
    }
    
    func tableView(_ tableView: NSTableView, shouldEdit tableColumn: NSTableColumn?, row: Int) -> Bool {
        return tableColumn?.identifier.rawValue != "RowHeader"
    }
    
    func tableViewSelectionDidChange(_ notification: Notification) {
    }
}

extension ViewController: NSTextFieldDelegate {
    func controlTextDidChange(_ notification: Notification) {
        isDocumentEdited = true
        updateWindowTitle()
    }
    
    func controlTextDidEndEditing(_ notification: Notification) {
        guard let textField = notification.object as? NSTextField else { return }
        
        let row = textField.tag + 1
        let columnIndex = tableView.column(for: textField)
        let column = columnIndex + 1
        
        if column > 1 {
            if currentWorksheet == nil {
                var worksheet = Worksheet(name: "Sheet1", rid: "rId1")
                worksheet.setCell(row: row, column: column, value: textField.stringValue)
                var newWorkbook = Workbook()
                newWorkbook.worksheets.append(worksheet)
                workbook = newWorkbook
                currentWorksheet = worksheet
            } else {
                currentWorksheet?.setCell(row: row, column: column, value: textField.stringValue)
            }
        }
    }
}
