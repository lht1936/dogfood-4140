import Foundation
import ZIPFoundation
import SWXMLHash

class ExcelReader {
    static func readWorkbook(from url: URL) throws -> Workbook {
        var workbook = Workbook()
        
        guard let archive = Archive(url: url, accessMode: .read) else {
            throw NSError(domain: "ExcelReader", code: 1, userInfo: [NSLocalizedDescriptionKey: "无法打开文件"])
        }
        
        try readSharedStrings(from: archive, into: &workbook)
        
        let worksheetInfo = try readWorkbookInfo(from: archive)
        
        for info in worksheetInfo {
            var worksheet = try readWorksheet(from: archive, name: info.name, rid: info.rid, sharedStrings: workbook.sharedStrings)
            workbook.worksheets.append(worksheet)
        }
        
        return workbook
    }
    
    private static func readSharedStrings(from archive: Archive, into workbook: inout Workbook) throws {
        guard let entry = archive["xl/sharedStrings.xml"] else {
            return
        }
        
        var data = Data()
        _ = try archive.extract(entry) { chunk in
            data.append(chunk)
        }
        
        let xml = XMLHash.parse(data)
        
        for siElement in xml["sst"]["si"].all {
            if let text = siElement["t"].element?.text {
                workbook.sharedStrings.append(text)
            } else {
                let rElements = siElement["r"].all
                if !rElements.isEmpty {
                    var combinedText = ""
                    for r in rElements {
                        if let t = r["t"].element?.text {
                            combinedText += t
                        }
                    }
                    workbook.sharedStrings.append(combinedText)
                } else {
                    workbook.sharedStrings.append("")
                }
            }
        }
    }
    
    private static func readWorkbookInfo(from archive: Archive) throws -> [(name: String, rid: String)] {
        guard let entry = archive["xl/workbook.xml"] else {
            throw NSError(domain: "ExcelReader", code: 2, userInfo: [NSLocalizedDescriptionKey: "无法找到工作簿文件"])
        }
        
        var data = Data()
        _ = try archive.extract(entry) { chunk in
            data.append(chunk)
        }
        
        let xml = XMLHash.parse(data)
        var worksheets: [(name: String, rid: String)] = []
        
        for sheetElement in xml["workbook"]["sheets"]["sheet"].all {
            if let name = sheetElement.attribute(by: "name")?.text,
               let rid = sheetElement.attribute(by: "r:id")?.text {
                worksheets.append((name: name, rid: rid))
            }
        }
        
        return worksheets
    }
    
    private static func readWorksheet(from archive: Archive, name: String, rid: String, sharedStrings: [String]) throws -> Worksheet {
        let relationshipsPath = "xl/_rels/workbook.xml.rels"
        var targetPath: String?
        
        if let relsEntry = archive[relationshipsPath] {
            var relsData = Data()
            _ = try archive.extract(relsEntry) { chunk in
                relsData.append(chunk)
            }
            
            let relsXml = XMLHash.parse(relsData)
            for relationship in relsXml["Relationships"]["Relationship"].all {
                if let id = relationship.attribute(by: "Id")?.text,
                   id == rid,
                   let target = relationship.attribute(by: "Target")?.text {
                    targetPath = "xl/\(target)"
                    break
                }
            }
        }
        
        guard let path = targetPath, let entry = archive[path] else {
            throw NSError(domain: "ExcelReader", code: 3, userInfo: [NSLocalizedDescriptionKey: "无法找到工作表: \(name)"])
        }
        
        var data = Data()
        _ = try archive.extract(entry) { chunk in
            data.append(chunk)
        }
        
        let xml = XMLHash.parse(data)
        var worksheet = Worksheet(name: name, rid: rid)
        
        for rowElement in xml["worksheet"]["sheetData"]["row"].all {
            guard let rowNumStr = rowElement.attribute(by: "r")?.text,
                  let rowNum = Int(rowNumStr) else {
                continue
            }
            
            for cElement in rowElement["c"].all {
                guard let ref = cElement.attribute(by: "r")?.text else {
                    continue
                }
                
                let (row, column) = parseCellReference(ref)
                var cell = Cell(reference: ref, row: row, column: column)
                
                if let type = cElement.attribute(by: "t")?.text {
                    cell.dataType = type
                    
                    if type == "s" {
                        if let vStr = cElement["v"].element?.text,
                           let index = Int(vStr),
                           index < sharedStrings.count {
                            cell.value = sharedStrings[index]
                        }
                    } else {
                        cell.value = cElement["v"].element?.text
                    }
                } else {
                    cell.value = cElement["v"].element?.text
                }
                
                worksheet.cells[ref] = cell
                
                if row > worksheet.maxRow {
                    worksheet.maxRow = row
                }
                if column > worksheet.maxColumn {
                    worksheet.maxColumn = column
                }
            }
        }
        
        return worksheet
    }
    
    private static func parseCellReference(_ ref: String) -> (row: Int, column: Int) {
        var columnStr = ""
        var rowStr = ""
        
        for char in ref {
            if char.isLetter {
                columnStr.append(char)
            } else if char.isNumber {
                rowStr.append(char)
            }
        }
        
        var column = 0
        for char in columnStr.uppercased() {
            if let asciiValue = char.asciiValue, asciiValue >= 65 && asciiValue <= 90 {
                let charValue = Int(asciiValue - 64)
                column = column * 26 + charValue
            }
        }
        
        let row = Int(rowStr) ?? 0
        
        return (row, column)
    }
}
