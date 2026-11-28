Imports System.Globalization
Imports System.IO
Imports System.Text.RegularExpressions
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly Excel2003 As XNamespace = "urn:schemas-microsoft-com:office:spreadsheet"
        Private Shared ReadOnly Excel2003Options As XNamespace = "urn:schemas-microsoft-com:office:excel"
        Private Shared ReadOnly FlatOpc As XNamespace = "http://schemas.microsoft.com/office/2006/xmlPackage"
        Private Shared ReadOnly XmlSpreadsheetReferences As New Regex(
            """(?:[^""]|"""")*""|'(?:[^']|'')*'|(?<![\p{L}\p{N}_.])(?:" &
            "R(?<row>\[[+-]?\d+\]|\d*)C(?<column>\[[+-]?\d+\]|\d*)|" &
            "(?<axis>[RC])(?<start>\[[+-]?\d+\]|\d*)\s*:\s*\k<axis>(?<end>\[[+-]?\d+\]|\d*))(?![\p{L}\p{N}_.!])",
            RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2))

        Private Function ConvertXmlWorkbookInput(source As MemoryStream) As MemoryStream
            Dim bytes = source.GetBuffer()
            If Not LooksLikeWorkbookXml(bytes, CInt(source.Length)) Then Return Nothing
            If source.Length > PackageLoadLimits.MaxXmlPartBytes Then Throw New InvalidDataException("The workbook XML exceeds the XML part size limit.")

            source.Position = 0
            Dim xml As XDocument
            Using reader = XmlReader.Create(source, PackageXmlReaderSettings())
                xml = XDocument.Load(reader)
            End Using

            Dim converted As New MemoryStream()
            Try
                If xml.Root.Name = Excel2003 + "Workbook" Then
                    ImportExcel2003Workbook(xml.Root, converted, LoadOptions.OpenXmlLegacyHeaderFooterCulture)
                ElseIf xml.Root.Name = FlatOpc + "package" Then
                    If xml.Root.Elements(FlatOpc + "part").Count() > PackageLoadLimits.MaxZipEntries Then
                        Throw New InvalidDataException("The Flat OPC workbook exceeds the package part count limit.")
                    End If
                    Using document = SpreadsheetDocument.FromFlatOpcDocument(xml, converted, isEditable:=True)
                    End Using
                Else
                    Throw New InvalidDataException("The XML is neither an Excel XML Spreadsheet workbook nor a Flat OPC package.")
                End If
                If converted.Length > PackageLoadLimits.MaxInputBytes Then Throw New InvalidDataException("The converted workbook exceeds the configured input size limit.")
                Return converted
            Catch
                converted.Dispose()
                Throw
            End Try
        End Function

        Private Shared Function LooksLikeWorkbookXml(bytes As Byte(), length As Integer) As Boolean
            If length >= 2 AndAlso ((bytes(0) = &HFF AndAlso bytes(1) = &HFE) OrElse
                (bytes(0) = &HFE AndAlso bytes(1) = &HFF)) Then Return True
            Dim index = If(length >= 3 AndAlso bytes(0) = &HEF AndAlso bytes(1) = &HBB AndAlso bytes(2) = &HBF, 3, 0)
            While index < length AndAlso (bytes(index) = 32 OrElse bytes(index) = 9 OrElse bytes(index) = 10 OrElse bytes(index) = 13)
                index += 1
            End While
            Return index < length AndAlso bytes(index) = AscW("<"c) OrElse
                (length >= 2 AndAlso bytes(0) = 0 AndAlso bytes(1) = AscW("<"c))
        End Function

        Private Shared Sub ImportExcel2003Workbook(root As XElement, output As Stream, headerFooterCulture As CultureInfo)
            Dim germanCodes = headerFooterCulture?.TwoLetterISOLanguageName = "de"
            If headerFooterCulture IsNot Nothing AndAlso Not headerFooterCulture.Equals(CultureInfo.InvariantCulture) AndAlso
                Not germanCodes AndAlso headerFooterCulture.TwoLetterISOLanguageName <> "en" Then
                Throw New NotSupportedException("The Excel XML Spreadsheet header and footer culture must be invariant, English, or German.")
            End If
            If root.Descendants(Excel2003Options + "PivotTable").Any() OrElse
                root.Descendants().Any(Function(element) element.Name.NamespaceName = "http://schemas.microsoft.com/office/excel/2003/xml") Then
                Throw New NotSupportedException("Import of pivot tables and XML mappings from Excel XML Spreadsheet is not supported.")
            End If

            Using document = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook)
                Dim workbook = document.AddWorkbookPart()
                Dim views As New BookViews()
                Dim view = views.AppendChild(New WorkbookView())
                Dim sheets As New Sheets()
                Dim workbookOptions = root.Element(Excel2003Options + "ExcelWorkbook")
                workbook.Workbook = New Workbook(
                    New WorkbookProperties With {.Date1904 = workbookOptions?.Element(Excel2003Options + "Date1904") IsNot Nothing},
                    views, sheets)
                Dim styles = ImportExcel2003Styles(root, workbook)
                Dim differential As New DifferentialFormats()
                Dim definedNames As New DefinedNames()
                AppendExcel2003DefinedNames(definedNames, root, Nothing)
                Dim names As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                For Each item In root.Elements(Excel2003 + "Worksheet")
                    Dim name = CStr(item.Attribute(Excel2003 + "Name"))
                    If String.IsNullOrWhiteSpace(name) OrElse name.Length > 31 OrElse Not names.Add(name) Then
                        Throw New InvalidDataException("Invalid or duplicate Excel XML Spreadsheet sheet name.")
                    End If
                    Dim worksheet = workbook.AddNewPart(Of WorksheetPart)()
                    ReadExcel2003Sheet(worksheet, item, styles, differential, germanCodes)
                    Dim options = item.Element(Excel2003Options + "WorksheetOptions")
                    Dim sheet As New Sheet With {.Name = name, .Id = workbook.GetIdOfPart(worksheet), .SheetId = CUInt(names.Count)}
                    Select Case CStr(options?.Element(Excel2003Options + "Visible"))
                        Case "SheetHidden" : sheet.State = SheetStateValues.Hidden
                        Case "SheetVeryHidden" : sheet.State = SheetStateValues.VeryHidden
                    End Select
                    If options?.Element(Excel2003Options + "Selected") IsNot Nothing AndAlso sheet.State Is Nothing Then view.ActiveTab = sheet.SheetId.Value - 1UI
                    sheets.AppendChild(sheet)
                    AppendExcel2003DefinedNames(definedNames, item, CUInt(names.Count - 1))
                Next
                If definedNames.HasChildren Then workbook.Workbook.AppendChild(definedNames)
                If differential.HasChildren Then
                    differential.Count = CUInt(differential.ChildElements.Count)
                    Dim stylePart = If(workbook.WorkbookStylesPart, workbook.AddNewPart(Of WorkbookStylesPart)())
                    If stylePart.Stylesheet Is Nothing Then stylePart.Stylesheet = New Stylesheet()
                    stylePart.Stylesheet.DifferentialFormats = differential
                End If
                If names.Count = 0 Then Throw New InvalidDataException("The Excel XML Spreadsheet has no worksheets.")
            End Using
        End Sub

        Private Shared Sub ReadExcel2003Sheet(part As WorksheetPart, item As XElement, styles As Dictionary(Of String, UInteger),
                                              differential As DifferentialFormats, germanCodes As Boolean)
            Dim table = item.Element(Excel2003 + "Table")
            Dim data As New SheetData()
            Dim worksheet As New Worksheet()
            part.Worksheet = worksheet
            Dim links As New Hyperlinks()
            Dim notes As New List(Of KeyValuePair(Of String, XElement))()
            Dim options = item.Element(Excel2003Options + "WorksheetOptions")
            AppendExcel2003SheetView(worksheet, options)
            If table IsNot Nothing Then AppendExcel2003Dimensions(worksheet, table, styles)
            worksheet.AppendChild(data)
            If table IsNot Nothing AndAlso (item.Elements(Excel2003 + "Table").Skip(1).Any() OrElse
                table.Attribute(Excel2003 + "TopCell") IsNot Nothing OrElse table.Attribute(Excel2003 + "LeftCell") IsNot Nothing) Then
                Throw New NotSupportedException("Import of multiple or offset Excel XML Spreadsheet tables is not supported.")
            End If
            Dim merges As New MergeCells()
            Dim rowNumber As Integer
            For Each row In item.Elements(Excel2003 + "Table").Elements(Excel2003 + "Row")
                rowNumber = ReadXmlSpreadsheetIndex(row, "Index", rowNumber + 1, rowNumber + 1, 65536)
                Dim destination As New Row With {.RowIndex = CUInt(rowNumber)}
                SetExcel2003RowLayout(row, destination, styles)
                Dim columnNumber As Integer = 0
                For Each source In row.Elements(Excel2003 + "Cell")
                    columnNumber = ReadXmlSpreadsheetIndex(source, "Index", columnNumber + 1, columnNumber + 1, 256)
                    Dim cell = ReadExcel2003Cell(source, rowNumber, columnNumber)
                    Dim style As UInteger
                    Dim styleName = CStr(source.Attribute(Excel2003 + "StyleID"))
                    If styleName IsNot Nothing AndAlso styles.TryGetValue(styleName, style) Then cell.StyleIndex = style
                    destination.AppendChild(cell)
                    AppendExcel2003CellLink(part, links, source, cell.CellReference.Value)
                    Dim note = source.Element(Excel2003 + "Comment")
                    If note IsNot Nothing Then notes.Add(New KeyValuePair(Of String, XElement)(cell.CellReference.Value, note))
                    Dim across = ReadXmlSpreadsheetIndex(source, "MergeAcross", 0, 0, 256 - columnNumber)
                    Dim down = ReadXmlSpreadsheetIndex(source, "MergeDown", 0, 0, 65536 - rowNumber)
                    If across + down > 0 Then
                        merges.AppendChild(New MergeCell With {.Reference = cell.CellReference.Value & ":" &
                            ExcelCell.LocalCellAddress(rowNumber + down - 1, columnNumber + across - 1)})
                    End If
                    columnNumber += across
                Next
                data.AppendChild(destination)
            Next
            If merges.HasChildren Then worksheet.AppendChild(merges)
            AppendExcel2003CellRules(worksheet, item, differential)
            If links.HasChildren Then worksheet.AppendChild(links)
            AppendExcel2003PageLayout(worksheet, options, germanCodes)
            AppendExcel2003PageBreaks(worksheet, item.Element(Excel2003Options + "PageBreaks"))
            AppendExcel2003Notes(part, notes)
        End Sub

        Private Shared Function ReadXmlSpreadsheetIndex(element As XElement, name As String, fallback As Integer, minimum As Integer, maximum As Integer) As Integer
            Dim value = CStr(element.Attribute(Excel2003 + name))
            Dim index = fallback
            If (value IsNot Nothing AndAlso Not Integer.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, index)) OrElse
                index < minimum OrElse index > maximum Then Throw New InvalidDataException("Invalid Excel XML Spreadsheet grid coordinate.")
            Return index
        End Function

        Private Shared Function ReadExcel2003Cell(source As XElement, row As Integer, column As Integer) As Cell
            Dim cell As New Cell With {.CellReference = ExcelCell.LocalCellAddress(row - 1, column - 1)}
            If source.Attribute(Excel2003 + "ArrayRange") IsNot Nothing Then
                Throw New NotSupportedException("Import of Excel XML Spreadsheet array formulas is not supported.")
            End If
            Dim formula = CStr(source.Attribute(Excel2003 + "Formula"))
            If formula IsNot Nothing Then
                cell.CellFormula = New CellFormula(ConvertExcel2003Formula(formula, row, column))
            End If
            Dim value = source.Element(Excel2003 + "Data")
            If value Is Nothing Then Return cell
            Select Case CStr(value.Attribute(Excel2003 + "Type"))
                Case "String"
                    If cell.CellFormula Is Nothing Then
                        cell.DataType = CellValues.InlineString
                        cell.InlineString = New InlineString()
                        AppendExcel2003RichText(cell.InlineString, value)
                        Return cell
                    End If
                    cell.DataType = CellValues.String
                    cell.CellValue = New CellValue(EncodeText(value.Value))
                Case "Number"
                    cell.DataType = CellValues.Number
                    cell.CellValue = New CellValue(XmlConvert.ToString(XmlConvert.ToDouble(value.Value)))
                Case "Boolean"
                    cell.DataType = CellValues.Boolean
                    cell.CellValue = New CellValue(If(XmlConvert.ToBoolean(value.Value), "1", "0"))
                Case "Error"
                    cell.DataType = CellValues.Error
                    cell.CellValue = New CellValue(value.Value)
                Case "DateTime"
                    cell.DataType = CellValues.Date
                    cell.CellValue = New CellValue(XmlConvert.ToString(XmlConvert.ToDateTime(value.Value, XmlDateTimeSerializationMode.RoundtripKind),
                        XmlDateTimeSerializationMode.RoundtripKind))
                Case Else
                    Throw New NotSupportedException("Unsupported cell data type in Excel XML Spreadsheet.")
            End Select
            Return cell
        End Function

        Private Shared Function ConvertExcel2003Formula(formula As String, row As Integer, column As Integer) As String
            If String.IsNullOrEmpty(formula) OrElse formula.Length < 2 OrElse formula(0) <> "="c Then
                Throw New InvalidDataException("Invalid Excel XML Spreadsheet formula or defined name.")
            End If
            Try
                Return XmlSpreadsheetReferences.Replace(formula.Substring(1), Function(token) ConvertXmlSpreadsheetReference(token, row, column))
            Catch ex As RegexMatchTimeoutException
                Throw New InvalidDataException("The Excel XML Spreadsheet formula could not be converted.", ex)
            End Try
        End Function

        Private Shared Function ConvertXmlSpreadsheetReference(token As Match, row As Integer, column As Integer) As String
            If token.Groups("axis").Success Then
                Dim isRow = String.Equals(token.Groups("axis").Value, "R", StringComparison.OrdinalIgnoreCase)
                Dim first = ConvertXmlSpreadsheetAxis(token.Groups("start").Value, isRow, row, column)
                Dim last = ConvertXmlSpreadsheetAxis(token.Groups("end").Value, isRow, row, column)
                Return If(first Is Nothing OrElse last Is Nothing, "#REF!", first & ":" & last)
            End If
            If Not token.Groups("row").Success Then Return token.Value
            Dim rowToken = token.Groups("row").Value
            Dim columnToken = token.Groups("column").Value
            Dim targetRow = ResolveXmlSpreadsheetReferenceAxis(rowToken, row)
            Dim targetColumn = ResolveXmlSpreadsheetReferenceAxis(columnToken, column)
            If targetRow < 1 OrElse targetRow > 65536 OrElse targetColumn < 1 OrElse targetColumn > 256 Then Return "#REF!"
            Dim address As New ExcelCell(Nothing, CInt(targetRow) - 1, CInt(targetColumn) - 1, ExcelCell.ValueTypes.All)
            Return address.Address(False, IsAbsoluteXmlSpreadsheetAxis(columnToken), IsAbsoluteXmlSpreadsheetAxis(rowToken))
        End Function

        Private Shared Function ConvertXmlSpreadsheetAxis(token As String, isRow As Boolean, row As Integer, column As Integer) As String
            Dim coordinate = ResolveXmlSpreadsheetReferenceAxis(token, If(isRow, row, column))
            If coordinate < 1 OrElse coordinate > If(isRow, 65536, 256) Then Return Nothing
            Dim index = CInt(coordinate)
            Dim reference = If(isRow, index.ToString(CultureInfo.InvariantCulture), ExcelCell.LocalCellAddress(0, index - 1).TrimEnd("1"c))
            Return If(IsAbsoluteXmlSpreadsheetAxis(token), "$" & reference, reference)
        End Function

        Private Shared Function IsAbsoluteXmlSpreadsheetAxis(token As String) As Boolean
            Return token.Length > 0 AndAlso token(0) <> "["c
        End Function

        Private Shared Function ResolveXmlSpreadsheetReferenceAxis(token As String, coordinate As Integer) As Long
            If token.Length = 0 Then Return coordinate
            Dim offset As Integer
            Dim absolute = IsAbsoluteXmlSpreadsheetAxis(token)
            Dim number = If(absolute, token, token.Substring(1, token.Length - 2))
            If Not Integer.TryParse(number, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, offset) Then Return -1
            Return If(absolute, offset, CLng(coordinate) + offset)
        End Function

    End Class

End Namespace
