import Foundation
import ZIPFoundation
import SWXMLHash

class ExcelWriter {
    static func writeWorkbook(_ workbook: Workbook, to url: URL, from originalURL: URL? = nil) throws {
        let tempDir = FileManager.default.temporaryDirectory.appendingPathComponent(UUID().uuidString)
        try FileManager.default.createDirectory(at: tempDir, withIntermediateDirectories: true)
        
        defer {
            try? FileManager.default.removeItem(at: tempDir)
        }
        
        if let originalURL = originalURL, FileManager.default.fileExists(atPath: originalURL.path) {
            try extractOriginalFile(originalURL, to: tempDir)
            try updateWorkbook(workbook, in: tempDir)
        } else {
            try createNewWorkbook(workbook, in: tempDir)
        }
        
        try createZipArchive(from: tempDir, to: url)
    }
    
    private static func extractOriginalFile(_ url: URL, to tempDir: URL) throws {
        guard let archive = Archive(url: url, accessMode: .read) else {
            throw NSError(domain: "ExcelWriter", code: 1, userInfo: [NSLocalizedDescriptionKey: "无法打开原始文件"])
        }
        
        for entry in archive {
            let entryPath = tempDir.appendingPathComponent(entry.path)
            let entryDir = entryPath.deletingLastPathComponent()
            
            if !FileManager.default.fileExists(atPath: entryDir.path) {
                try FileManager.default.createDirectory(at: entryDir, withIntermediateDirectories: true)
            }
            
            if entry.type == .directory {
                try FileManager.default.createDirectory(at: entryPath, withIntermediateDirectories: true)
            } else {
                var data = Data()
                _ = try archive.extract(entry) { chunk in
                    data.append(chunk)
                }
                try data.write(to: entryPath)
            }
        }
    }
    
    private static func updateWorkbook(_ workbook: Workbook, in tempDir: URL) throws {
        let xlDir = tempDir.appendingPathComponent("xl")
        let worksheetsDir = xlDir.appendingPathComponent("worksheets")
        
        let sharedStrings = collectSharedStrings(from: workbook)
        try writeSharedStrings(sharedStrings, to: xlDir)
        
        var sharedStringIndex: [String: Int] = [:]
        for (index, string) in sharedStrings.enumerated() {
            sharedStringIndex[string] = index
        }
        
        for (index, worksheet) in workbook.worksheets.enumerated() {
            let worksheetPath = worksheetsDir.appendingPathComponent("sheet\(index + 1).xml")
            try updateWorksheet(worksheet, at: worksheetPath, sharedStringIndex: sharedStringIndex)
        }
    }
    
    private static func collectSharedStrings(from workbook: Workbook) -> [String] {
        var sharedStrings: Set<String> = []
        
        for worksheet in workbook.worksheets {
            for (_, cell) in worksheet.cells {
                if let value = cell.value, !value.isEmpty {
                    let isNumeric = Double(value) != nil
                    if !isNumeric {
                        sharedStrings.insert(value)
                    }
                }
            }
        }
        
        return Array(sharedStrings)
    }
    
    private static func writeSharedStrings(_ sharedStrings: [String], to xlDir: URL) throws {
        let sharedStringsPath = xlDir.appendingPathComponent("sharedStrings.xml")
        
        var xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        xml += "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"\(sharedStrings.count)\" uniqueCount=\"\(sharedStrings.count)\">\n"
        
        for string in sharedStrings {
            xml += "  <si><t>\(escapeXml(string))</t></si>\n"
        }
        
        xml += "</sst>"
        
        try xml.data(using: .utf8)?.write(to: sharedStringsPath)
    }
    
    private static func updateWorksheet(_ worksheet: Worksheet, at path: URL, sharedStringIndex: [String: Int]) throws {
        guard FileManager.default.fileExists(atPath: path.path) else {
            try createNewWorksheet(worksheet, at: path, sharedStringIndex: sharedStringIndex)
            return
        }
        
        let data = try Data(contentsOf: path)
        let xml = XMLHash.parse(data)
        
        var newXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        newXml += "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x14ac xr xr2 xr3\" xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\" xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\" xmlns:xr3=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision3\">\n"
        
        if let dimension = xml["worksheet"]["dimension"].element {
            newXml += "  <dimension ref=\"\(dimension.attribute(by: "ref")?.text ?? "A1")\"/>\n"
        }
        
        if let sheetViews = xml["worksheet"]["sheetViews"].element {
            newXml += "  <sheetViews>\n"
            for sheetView in sheetViews.children {
                if let element = sheetView.element {
                    newXml += "    <sheetView"
                    for attr in element.allAttributes {
                        newXml += " \(attr.key)=\"\(attr.value.text)\""
                    }
                    newXml += ">\n"
                    
                    for child in sheetView.children {
                        if let childElement = child.element {
                            newXml += "      <\(childElement.name)"
                            for attr in childElement.allAttributes {
                                newXml += " \(attr.key)=\"\(attr.value.text)\""
                            }
                            newXml += "/>\n"
                        }
                    }
                    newXml += "    </sheetView>\n"
                }
            }
            newXml += "  </sheetViews>\n"
        }
        
        if let sheetFormat = xml["worksheet"]["sheetFormatPr"].element {
            newXml += "  <sheetFormatPr"
            for attr in sheetFormat.allAttributes {
                newXml += " \(attr.key)=\"\(attr.value.text)\""
            }
            newXml += "/>\n"
        }
        
        newXml += "  <sheetData>\n"
        
        var rows: [Int: [Int: Cell]] = [:]
        for (_, cell) in worksheet.cells {
            if rows[cell.row] == nil {
                rows[cell.row] = [:]
            }
            rows[cell.row]?[cell.column] = cell
        }
        
        let sortedRows = rows.keys.sorted()
        
        for rowNum in sortedRows {
            guard let cells = rows[rowNum] else { continue }
            
            newXml += "    <row r=\"\(rowNum)\""
            
            let existingRow = xml["worksheet"]["sheetData"]["row"].all.first { element in
                element.attribute(by: "r")?.text == "\(rowNum)"
            }
            
            if let existingRow = existingRow {
                for attr in existingRow.allAttributes where attr.key != "r" {
                    newXml += " \(attr.key)=\"\(attr.value.text)\""
                }
            }
            
            newXml += ">\n"
            
            let sortedColumns = cells.keys.sorted()
            for colNum in sortedColumns {
                guard let cell = cells[colNum] else { continue }
                
                if let value = cell.value, !value.isEmpty {
                    newXml += "      <c r=\"\(cell.reference)\""
                    
                    let isNumeric = Double(value) != nil
                    if isNumeric {
                        newXml += ">\n"
                        newXml += "        <v>\(value)</v>\n"
                    } else if let index = sharedStringIndex[value] {
                        newXml += " t=\"s\">\n"
                        newXml += "        <v>\(index)</v>\n"
                    } else {
                        newXml += ">\n"
                        newXml += "        <v>\(value)</v>\n"
                    }
                    
                    newXml += "      </c>\n"
                }
            }
            
            newXml += "    </row>\n"
        }
        
        newXml += "  </sheetData>\n"
        
        if let pageMargins = xml["worksheet"]["pageMargins"].element {
            newXml += "  <pageMargins"
            for attr in pageMargins.allAttributes {
                newXml += " \(attr.key)=\"\(attr.value.text)\""
            }
            newXml += "/>\n"
        }
        
        newXml += "</worksheet>"
        
        try newXml.data(using: .utf8)?.write(to: path)
    }
    
    private static func createNewWorkbook(_ workbook: Workbook, in tempDir: URL) throws {
        let xlDir = tempDir.appendingPathComponent("xl")
        let worksheetsDir = xlDir.appendingPathComponent("worksheets")
        let relsDir = tempDir.appendingPathComponent("_rels")
        let xlRelsDir = xlDir.appendingPathComponent("_rels")
        
        try FileManager.default.createDirectory(at: worksheetsDir, withIntermediateDirectories: true)
        try FileManager.default.createDirectory(at: relsDir, withIntermediateDirectories: true)
        try FileManager.default.createDirectory(at: xlRelsDir, withIntermediateDirectories: true)
        
        let contentTypesXml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
          <Default Extension="xml" ContentType="application/xml"/>
          <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
          <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
          <Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
          <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
          <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
        </Types>
        """
        try contentTypesXml.data(using: .utf8)?.write(to: tempDir.appendingPathComponent("[Content_Types].xml"))
        
        let relsXml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
        </Relationships>
        """
        try relsXml.data(using: .utf8)?.write(to: relsDir.appendingPathComponent(".rels"))
        
        let workbookXml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <bookViews>
            <workbookView xWindow="0" yWindow="0" windowWidth="1920" windowHeight="1057"/>
          </bookViews>
          <sheets>
            <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
          </sheets>
          <calcPr calcId="191029"/>
        </workbook>
        """
        try workbookXml.data(using: .utf8)?.write(to: xlDir.appendingPathComponent("workbook.xml"))
        
        let xlRelsXml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
          <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
          <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
          <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
        </Relationships>
        """
        try xlRelsXml.data(using: .utf8)?.write(to: xlRelsDir.appendingPathComponent("workbook.xml.rels"))
        
        let stylesXml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <fonts count="1" x14ac:knownFonts="1">
            <font>
              <sz val="11"/>
              <color theme="1"/>
              <name val="Calibri"/>
              <family val="2"/>
              <scheme val="minor"/>
            </font>
          </fonts>
          <fills count="2">
            <fill>
              <patternFill patternType="none"/>
            </fill>
            <fill>
              <patternFill patternType="gray125"/>
            </fill>
          </fills>
          <borders count="1">
            <border>
              <left/>
              <right/>
              <top/>
              <bottom/>
              <diagonal/>
            </border>
          </borders>
          <cellStyleXfs count="1">
            <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
          </cellStyleXfs>
          <cellXfs count="1">
            <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
          </cellXfs>
          <cellStyles count="1">
            <cellStyle name="Normal" xfId="0" builtinId="0"/>
          </cellStyles>
          <dxfs count="0"/>
          <tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
          <extLst>
            <ext uri="{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
              <x14:slicerStyles defaultSlicerStyle="SlicerStyleLight1"/>
            </ext>
          </extLst>
        </styleSheet>
        """
        try stylesXml.data(using: .utf8)?.write(to: xlDir.appendingPathComponent("styles.xml"))
        
        let themeDir = xlDir.appendingPathComponent("theme")
        try FileManager.default.createDirectory(at: themeDir, withIntermediateDirectories: true)
        
        let themeXml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
          <a:themeElements>
            <a:clrScheme name="Office">
              <a:dk1>
                <a:sysClr val="windowText" lastClr="000000"/>
              </a:dk1>
              <a:lt1>
                <a:sysClr val="window" lastClr="FFFFFF"/>
              </a:lt1>
              <a:dk2>
                <a:srgbClr val="44546A"/>
              </a:dk2>
              <a:lt2>
                <a:srgbClr val="E7E6E6"/>
              </a:lt2>
              <a:accent1>
                <a:srgbClr val="5B9BD5"/>
              </a:accent1>
              <a:accent2>
                <a:srgbClr val="ED7D31"/>
              </a:accent2>
              <a:accent3>
                <a:srgbClr val="70AD47"/>
              </a:accent3>
              <a:accent4>
                <a:srgbClr val="FFC000"/>
              </a:accent4>
              <a:accent5>
                <a:srgbClr val="7030A0"/>
              </a:accent5>
              <a:accent6>
                <a:srgbClr val="4472C4"/>
              </a:accent6>
              <a:hlink>
                <a:srgbClr val="0563C1"/>
              </a:hlink>
              <a:folHlink>
                <a:srgbClr val="954F72"/>
              </a:folHlink>
            </a:clrScheme>
            <a:fontScheme name="Office">
              <a:majorFont>
                <a:latin typeface="Calibri Light"/>
                <a:ea typeface=""/>
                <a:cs typeface=""/>
              </a:majorFont>
              <a:minorFont>
                <a:latin typeface="Calibri"/>
                <a:ea typeface=""/>
                <a:cs typeface=""/>
              </a:minorFont>
            </a:fontScheme>
            <a:fmtScheme name="Office">
              <a:fillStyleLst>
                <a:solidFill>
                  <a:schemeClr val="phClr"/>
                </a:solidFill>
                <a:gradFill rotWithShape="1">
                  <a:gsLst>
                    <a:gs pos="0">
                      <a:schemeClr val="phClr">
                        <a:tint val="50000"/>
                        <a:satMod val="300000"/>
                      </a:schemeClr>
                    </a:gs>
                    <a:gs pos="35000">
                      <a:schemeClr val="phClr">
                        <a:tint val="37000"/>
                        <a:satMod val="300000"/>
                      </a:schemeClr>
                    </a:gs>
                    <a:gs pos="100000">
                      <a:schemeClr val="phClr">
                        <a:tint val="15000"/>
                        <a:satMod val="350000"/>
                      </a:schemeClr>
                    </a:gs>
                  </a:gsLst>
                  <a:lin ang="16200000" scaled="1"/>
                </a:gradFill>
                <a:gradFill rotWithShape="1">
                  <a:gsLst>
                    <a:gs pos="0">
                      <a:schemeClr val="phClr">
                        <a:shade val="51000"/>
                        <a:satMod val="130000"/>
                      </a:schemeClr>
                    </a:gs>
                    <a:gs pos="80000">
                      <a:schemeClr val="phClr">
                        <a:shade val="93000"/>
                        <a:satMod val="130000"/>
                      </a:schemeClr>
                    </a:gs>
                    <a:gs pos="100000">
                      <a:schemeClr val="phClr">
                        <a:shade val="94000"/>
                        <a:satMod val="135000"/>
                      </a:schemeClr>
                    </a:gs>
                  </a:gsLst>
                  <a:lin ang="16200000" scaled="0"/>
                </a:gradFill>
              </a:fillStyleLst>
              <a:lnStyleLst>
                <a:ln w="9525" cap="flat" cmpd="sng" algn="ctr">
                  <a:solidFill>
                    <a:schemeClr val="phClr">
                      <a:shade val="95000"/>
                      <a:satMod val="105000"/>
                    </a:schemeClr>
                  </a:solidFill>
                  <a:prstDash val="solid"/>
                  <a:miter lim="800000"/>
                </a:ln>
                <a:ln w="25400" cap="flat" cmpd="sng" algn="ctr">
                  <a:solidFill>
                    <a:schemeClr val="phClr"/>
                  </a:solidFill>
                  <a:prstDash val="solid"/>
                  <a:miter lim="800000"/>
                </a:ln>
                <a:ln w="38100" cap="flat" cmpd="sng" algn="ctr">
                  <a:solidFill>
                    <a:schemeClr val="phClr"/>
                  </a:solidFill>
                  <a:prstDash val="solid"/>
                  <a:miter lim="800000"/>
                </a:ln>
              </a:lnStyleLst>
              <a:effectStyleLst>
                <a:effectStyle>
                  <a:effectLst>
                    <a:outerShdw blurRad="40000" dist="20000" dir="5400000" rotWithShape="0">
                      <a:srgbClr val="000000">
                        <a:alpha val="63000"/>
                      </a:srgbClr>
                    </a:outerShdw>
                  </a:effectLst>
                </a:effectStyle>
                <a:effectStyle>
                  <a:effectLst>
                    <a:outerShdw blurRad="57150" dist="22860" dir="5400000" rotWithShape="0">
                      <a:srgbClr val="000000">
                        <a:alpha val="57000"/>
                      </a:srgbClr>
                    </a:outerShdw>
                  </a:effectLst>
                </a:effectStyle>
                <a:effectStyle>
                  <a:effectLst>
                    <a:outerShdw blurRad="76200" dist="38100" dir="5400000" rotWithShape="0">
                      <a:srgbClr val="000000">
                        <a:alpha val="46000"/>
                      </a:srgbClr>
                    </a:outerShdw>
                  </a:effectLst>
                  <a:scene3d>
                    <a:camera prst="orthographicFront">
                      <a:rot lat="0" lon="0" rev="0"/>
                    </a:camera>
                    <a:lightRig rig="threePt" dir="t">
                      <a:rot lat="0" lon="0" rev="1200000"/>
                    </a:lightRig>
                  </a:scene3d>
                  <a:sp3d>
                    <a:bevelT w="63500" h="25400"/>
                    <a:contourClr>
                      <a:schemeClr val="accent1">
                        <a:alpha val="0"/>
                      </a:schemeClr>
                    </a:contourClr>
                  </a:sp3d>
                </a:effectStyle>
              </a:effectStyleLst>
              <a:bgFillStyleLst>
                <a:solidFill>
                  <a:schemeClr val="phClr"/>
                </a:solidFill>
                <a:gradFill rotWithShape="1">
                  <a:gsLst>
                    <a:gs pos="0">
                      <a:schemeClr val="phClr">
                        <a:tint val="40000"/>
                        <a:satMod val="350000"/>
                      </a:schemeClr>
                    </a:gs>
                    <a:gs pos="40000">
                      <a:schemeClr val="phClr">
                        <a:tint val="45000"/>
                        <a:shade val="99000"/>
                        <a:satMod val="350000"/>
                      </a:schemeClr>
                    </a:gs>
                    <a:gs pos="100000">
                      <a:schemeClr val="phClr">
                        <a:shade val="20000"/>
                        <a:satMod val="255000"/>
                      </a:schemeClr>
                    </a:gs>
                  </a:gsLst>
                  <a:path path="circle">
                    <a:fillToRect l="50000" t="-80000" r="50000" b="180000"/>
                  </a:path>
                </a:gradFill>
                <a:gradFill rotWithShape="1">
                  <a:gsLst>
                    <a:gs pos="0">
                      <a:schemeClr val="phClr">
                        <a:tint val="80000"/>
                        <a:satMod val="300000"/>
                      </a:schemeClr>
                    </a:gs>
                    <a:gs pos="100000">
                      <a:schemeClr val="phClr">
                        <a:shade val="30000"/>
                        <a:satMod val="200000"/>
                      </a:schemeClr>
                    </a:gs>
                  </a:gsLst>
                  <a:path path="circle">
                    <a:fillToRect l="50000" t="50000" r="50000" b="50000"/>
                  </a:path>
                </a:gradFill>
              </a:bgFillStyleLst>
            </a:fmtScheme>
          </a:themeElements>
          <a:objectDefaults/>
          <a:extraClrSchemeLst/>
        </a:theme>
        """
        try themeXml.data(using: .utf8)?.write(to: themeDir.appendingPathComponent("theme1.xml"))
        
        let sharedStrings = collectSharedStrings(from: workbook)
        try writeSharedStrings(sharedStrings, to: xlDir)
        
        var sharedStringIndex: [String: Int] = [:]
        for (index, string) in sharedStrings.enumerated() {
            sharedStringIndex[string] = index
        }
        
        if let firstWorksheet = workbook.worksheets.first {
            try createNewWorksheet(firstWorksheet, at: worksheetsDir.appendingPathComponent("sheet1.xml"), sharedStringIndex: sharedStringIndex)
        } else {
            let defaultWorksheet = Worksheet(name: "Sheet1", rid: "rId1")
            try createNewWorksheet(defaultWorksheet, at: worksheetsDir.appendingPathComponent("sheet1.xml"), sharedStringIndex: [:])
        }
    }
    
    private static func createNewWorksheet(_ worksheet: Worksheet, at path: URL, sharedStringIndex: [String: Int]) throws {
        var xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        xml += "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x14ac xr xr2 xr3\" xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\" xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\" xmlns:xr3=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision3\">\n"
        
        let maxRow = max(worksheet.maxRow, 1)
        let maxCol = max(worksheet.maxColumn, 1)
        let maxRef = cellReference(forRow: maxRow, column: maxCol)
        xml += "  <dimension ref=\"A1:\(maxRef)\"/>\n"
        
        xml += "  <sheetViews>\n"
        xml += "    <sheetView tabSelected=\"1\" workbookViewId=\"0\">\n"
        xml += "      <selection activeCell=\"A1\" sqref=\"A1\"/>\n"
        xml += "    </sheetView>\n"
        xml += "  </sheetViews>\n"
        
        xml += "  <sheetFormatPr defaultRowHeight=\"15\" x14ac:dyDescent=\"0.25\"/>\n"
        
        xml += "  <sheetData>\n"
        
        var rows: [Int: [Int: Cell]] = [:]
        for (_, cell) in worksheet.cells {
            if rows[cell.row] == nil {
                rows[cell.row] = [:]
            }
            rows[cell.row]?[cell.column] = cell
        }
        
        let sortedRows = rows.keys.sorted()
        
        for rowNum in sortedRows {
            guard let cells = rows[rowNum] else { continue }
            
            xml += "    <row r=\"\(rowNum)\" x14ac:dyDescent=\"0.25\">\n"
            
            let sortedColumns = cells.keys.sorted()
            for colNum in sortedColumns {
                guard let cell = cells[colNum] else { continue }
                
                if let value = cell.value, !value.isEmpty {
                    xml += "      <c r=\"\(cell.reference)\""
                    
                    let isNumeric = Double(value) != nil
                    if isNumeric {
                        xml += ">\n"
                        xml += "        <v>\(value)</v>\n"
                    } else if let index = sharedStringIndex[value] {
                        xml += " t=\"s\">\n"
                        xml += "        <v>\(index)</v>\n"
                    } else {
                        xml += ">\n"
                        xml += "        <v>\(value)</v>\n"
                    }
                    
                    xml += "      </c>\n"
                }
            }
            
            xml += "    </row>\n"
        }
        
        xml += "  </sheetData>\n"
        xml += "  <pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>\n"
        xml += "</worksheet>"
        
        try xml.data(using: .utf8)?.write(to: path)
    }
    
    private static func createZipArchive(from directory: URL, to url: URL) throws {
        if FileManager.default.fileExists(atPath: url.path) {
            try FileManager.default.removeItem(at: url)
        }
        
        guard let archive = Archive(url: url, accessMode: .create) else {
            throw NSError(domain: "ExcelWriter", code: 2, userInfo: [NSLocalizedDescriptionKey: "无法创建输出文件"])
        }
        
        let fileManager = FileManager.default
        let enumerator = fileManager.enumerator(at: directory, includingPropertiesForKeys: [.isRegularFileKey], options: [])
        
        while let fileURL = enumerator?.nextObject() as? URL {
            let resourceValues = try fileURL.resourceValues(forKeys: [.isRegularFileKey])
            guard resourceValues.isRegularFile == true else { continue }
            
            let relativePath = fileURL.path.replacingOccurrences(of: directory.path + "/", with: "")
            let data = try Data(contentsOf: fileURL)
            
            try archive.addEntry(with: relativePath, type: .file, uncompressedSize: Int64(data.count), provider: { (position, size) -> Data in
                return data.subdata(in: Int(position)..<Int(position + size))
            })
        }
    }
    
    private static func escapeXml(_ string: String) -> String {
        var result = string
        result = result.replacingOccurrences(of: "&", with: "&amp;")
        result = result.replacingOccurrences(of: "<", with: "&lt;")
        result = result.replacingOccurrences(of: ">", with: "&gt;")
        result = result.replacingOccurrences(of: "\"", with: "&quot;")
        result = result.replacingOccurrences(of: "'", with: "&apos;")
        return result
    }
    
    private static func cellReference(forRow row: Int, column: Int) -> String {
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
