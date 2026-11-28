Imports System.IO
Imports System.IO.Compression
Imports System.Text
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports NUnit.Framework

<TestFixture>
Public Class OpenXmlWorkbookFormatCompatibilityTest

    Private Shared ReadOnly Options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
        .DisableCalculationEngine = False
    }

    <Test>
    Public Sub Excel2003XmlPreservesSparseCellsCachedFormulasDatesAndMerges()
        Dim xml = <?xml version="1.0"?>
                  <ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:x="urn:schemas-microsoft-com:office:excel">
                      <ss:Styles>
                          <ss:Style ss:ID="date"><ss:NumberFormat ss:Format="yyyy-mm-dd"/></ss:Style>
                      </ss:Styles>
                      <ss:Worksheet ss:Name="Summary">
                          <ss:Table>
                              <ss:Row>
                                  <ss:Cell ss:Formula="=Inputs!R[1]C+1"><ss:Data ss:Type="Number">85</ss:Data></ss:Cell>
                              </ss:Row>
                              <ss:Row>
                                  <ss:Cell ss:Index="2" ss:MergeAcross="1"><ss:Data ss:Type="String">merged</ss:Data></ss:Cell>
                                  <ss:Cell><ss:Data ss:Type="Boolean">1</ss:Data></ss:Cell>
                              </ss:Row>
                              <ss:Row><ss:Cell ss:Formula="=&quot;R1C1&quot;"><ss:Data ss:Type="String">R1C1</ss:Data></ss:Cell></ss:Row>
                          </ss:Table>
                          <x:WorksheetOptions><x:Selected/></x:WorksheetOptions>
                      </ss:Worksheet>
                      <ss:Worksheet ss:Name="Inputs">
                          <ss:Table>
                              <ss:Row><ss:Cell><ss:Data ss:Type="Number">42</ss:Data></ss:Cell></ss:Row>
                              <ss:Row><ss:Cell ss:Formula="=SUM(R[-1]:R[-1])*2"><ss:Data ss:Type="Number">84</ss:Data></ss:Cell></ss:Row>
                              <ss:Row ss:Index="4"><ss:Cell ss:Index="3"><ss:Data ss:Type="String">sparse</ss:Data></ss:Cell></ss:Row>
                              <ss:Row><ss:Cell ss:StyleID="date"><ss:Data ss:Type="DateTime">2024-01-01T00:00:00.000</ss:Data></ss:Cell></ss:Row>
                          </ss:Table>
                      </ss:Worksheet>
                  </ss:Workbook>
        Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook As New OpenXmlExcelDataOperations(Encoding.UTF8.GetBytes(xml.ToString()), Options)
                Assert.That(workbook.SelectedSheetName(), [Is].EqualTo("Summary"))
                Assert.That(workbook.LookupCellValue(Of String)("Inputs", 3, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("sparse"))
                Assert.That(workbook.LookupCellValue(Of DateTime)("Inputs", 4, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(New DateTime(2024, 1, 1)))
                Assert.That(workbook.LookupCellFormat("Inputs", 4, 0), [Is].EqualTo("yyyy-mm-dd"))
                Assert.That(workbook.LookupCellValue(Of Double)("Summary", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(85))
                Assert.That(workbook.MergedCells("Summary").Count, [Is].EqualTo(1))
                Assert.That(workbook.LookupCellValue(Of Boolean)("Summary", 1, 3, FormulaCalculationMode.UseCachedValueOnly), [Is].True)
                Assert.That(workbook.LookupCellValue(Of String)("Summary", 2, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("R1C1"))
                workbook.WriteCellValue("Inputs", 0, 0, 50)
                workbook.SaveCopyAs(path, recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using saved As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, Options)
                Assert.That(saved.LookupCellValue(Of Double)("Summary", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(101))
                Assert.That(saved.LookupCellValue(Of String)("Summary", 2, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("R1C1"))
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <Test>
    Public Sub Excel2003LayoutPersistsInTheConvertedOpenXmlParts()
        Dim xml = <ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:x="urn:schemas-microsoft-com:office:excel">
                      <ss:Styles>
                          <ss:Style ss:ID="Default" ss:Name="Normal"><ss:Font ss:FontName="Calibri" ss:Size="11"/></ss:Style>
                          <ss:Style ss:ID="Heading">
                              <ss:Font ss:Color="#C02030" ss:Bold="1"/>
                              <ss:Alignment ss:Horizontal="Center" ss:Vertical="Top" ss:WrapText="1" ss:Rotate="-45"/>
                              <ss:Interior ss:Color="#DDEEFF" ss:Pattern="Solid"/>
                              <ss:Borders><ss:Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="2" ss:Color="#102030"/></ss:Borders>
                          </ss:Style>
                          <ss:Style ss:ID="Child" ss:Parent="Heading"><ss:Font ss:Italic="1"/></ss:Style>
                      </ss:Styles>
                      <ss:Names><ss:NamedRange ss:Name="TestAmount" ss:RefersTo="=Layout!R3C1"/></ss:Names>
                      <ss:Worksheet ss:Name="Layout">
                          <ss:Names>
                              <ss:NamedRange ss:Name="Print_Area" ss:RefersTo="=Layout!R1C1:R10C2"/>
                              <ss:NamedRange ss:Name="Print_Titles" ss:RefersTo="=Layout!R1,Layout!C1"/>
                          </ss:Names>
                          <ss:Table ss:DefaultRowHeight="18" ss:DefaultColumnWidth="60">
                              <ss:Column ss:Index="2" ss:Span="1" ss:Width="84" ss:StyleID="Heading"/>
                              <ss:Row ss:Index="2" ss:Height="31" ss:StyleID="Heading">
                                  <ss:Cell ss:StyleID="Child"><ss:Data ss:Type="String">Layout sample</ss:Data></ss:Cell>
                              </ss:Row>
                              <ss:Row ss:Hidden="1"><ss:Cell><ss:Data ss:Type="Number">42</ss:Data></ss:Cell></ss:Row>
                          </ss:Table>
                          <x:WorksheetOptions>
                              <x:PageSetup>
                                  <x:Layout x:Orientation="Landscape" x:CenterHorizontal="1"/>
                                  <x:Header x:Margin="0.4" x:Data="&amp;CExample"/>
                                  <x:Footer x:Margin="0.5" x:Data="&amp;R&amp;P"/>
                                  <x:PageMargins x:Left="0.8" x:Right="0.85" x:Top="0.9" x:Bottom="0.95"/>
                              </x:PageSetup>
                              <x:FitToPage/>
                              <x:Print><x:PaperSizeIndex>9</x:PaperSizeIndex><x:FitWidth>1</x:FitWidth><x:FitHeight>2</x:FitHeight></x:Print>
                              <x:FreezePanes/><x:SplitHorizontal>1</x:SplitHorizontal><x:TopRowBottomPane>1</x:TopRowBottomPane>
                              <x:DoNotDisplayGridlines/><x:Zoom>125</x:Zoom>
                          </x:WorksheetOptions>
                          <x:PageBreaks><x:RowBreaks><x:RowBreak><x:Row>4</x:Row><x:ColEnd>1</x:ColEnd></x:RowBreak></x:RowBreaks></x:PageBreaks>
                      </ss:Worksheet>
                  </ss:Workbook>
        Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook As New OpenXmlExcelDataOperations(Encoding.UTF8.GetBytes(xml.ToString()), Options)
                workbook.SaveCopyAs(path, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using document = SpreadsheetDocument.Open(path, False)
                Dim part = document.WorkbookPart
                Dim sheet = part.WorksheetParts.Single().Worksheet
                Dim row = sheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.SheetData)().Elements(Of DocumentFormat.OpenXml.Spreadsheet.Row)().First()
                Dim cell = row.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Cell)().Single()
                Dim styles = part.WorkbookStylesPart.Stylesheet
                Dim style = styles.CellFormats.Elements(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)().ElementAt(CInt(cell.StyleIndex.Value))
                Dim font = styles.Fonts.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Font)().ElementAt(CInt(style.FontId.Value))
                Dim fill = styles.Fills.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Fill)().ElementAt(CInt(style.FillId.Value))
                Dim border = styles.Borders.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Border)().ElementAt(CInt(style.BorderId.Value))
                Assert.That(font.FontName.Val.Value, [Is].EqualTo("Calibri"))
                Assert.That(font.Bold.Val.Value AndAlso font.Italic.Val.Value, [Is].True)
                Assert.That(font.Color.Rgb.Value, [Is].EqualTo("FFC02030"))
                Assert.That(fill.PatternFill.ForegroundColor.Rgb.Value, [Is].EqualTo("FFDDEEFF"))
                Assert.That(border.BottomBorder.Color.Rgb.Value, [Is].EqualTo("FF102030"))
                Assert.That(style.Alignment.TextRotation.Value, [Is].EqualTo(135))
                Assert.That(style.Alignment.WrapText.Value, [Is].True)
                Assert.That(row.Height.Value, [Is].EqualTo(31))
                Assert.That(row.NextSibling(Of DocumentFormat.OpenXml.Spreadsheet.Row)().Hidden.Value, [Is].True)
                Dim columns = sheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Columns)()
                Dim column = columns.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Column)()
                Assert.That(column.Min.Value, [Is].EqualTo(2))
                Assert.That(column.Max.Value, [Is].EqualTo(3))
                Dim view = sheet.SheetViews.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.SheetView)()
                Assert.That(view.ZoomScale.Value, [Is].EqualTo(125))
                Assert.That(view.ShowGridLines.Value, [Is].False)
                Assert.That(view.Pane.TopLeftCell.Value, [Is].EqualTo("A2"))
                Assert.That(sheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.PageSetup)().Orientation.Value,
                            [Is].EqualTo(DocumentFormat.OpenXml.Spreadsheet.OrientationValues.Landscape))
                Assert.That(sheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.PageSetup)().FitToHeight.Value, [Is].EqualTo(2))
                Assert.That(sheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.PageMargins)().Left.Value, [Is].EqualTo(0.8))
                Assert.That(sheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.HeaderFooter)().OddHeader.InnerText, [Is].EqualTo("&CExample"))
                Dim pageBreak = sheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.RowBreaks)().
                    GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Break)()
                Assert.That(pageBreak.Id.Value, [Is].EqualTo(4))
                Dim names = part.Workbook.DefinedNames.Elements(Of DocumentFormat.OpenXml.Spreadsheet.DefinedName)().
                    ToDictionary(Function(name) name.Name.Value, Function(name) name.Text)
                Assert.That(names("TestAmount"), [Is].EqualTo("Layout!$A$3"))
                Assert.That(names("_xlnm.Print_Area"), [Is].EqualTo("Layout!$A$1:$B$10"))
                Assert.That(names("_xlnm.Print_Titles"), [Is].EqualTo("Layout!$1:$1,Layout!$A:$A"))
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <Test>
    Public Sub Excel2003ImportsRichTextNotesHyperlinksCellRulesAndLocalizedHeaders()
        Dim xml = <ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:x="urn:schemas-microsoft-com:office:excel"
                               xmlns:html="http://www.w3.org/TR/REC-html40">
                      <ss:Worksheet ss:Name="Layout">
                          <ss:Table>
                              <ss:Row>
                                  <ss:Cell ss:HRef="https://example.invalid/" x:HRefScreenTip="The link">
                                      <ss:Data ss:Type="String"><html:B>Bold</html:B> plain</ss:Data>
                                      <ss:Comment ss:Author="Test author">
                                          <ss:Data><html:I>Note text</html:I></ss:Data>
                                      </ss:Comment>
                                  </ss:Cell>
                              </ss:Row>
                          </ss:Table>
                          <x:WorksheetOptions>
                              <x:PageSetup><x:Header x:Data="&amp;ZPage &amp;S/&amp;A &amp;&amp;"/></x:PageSetup>
                          </x:WorksheetOptions>
                          <x:DataValidation>
                              <x:Range>R2C1:R3C2</x:Range><x:Type>Whole</x:Type><x:Min>1</x:Min><x:Max>100</x:Max>
                              <x:InputTitle>Input</x:InputTitle><x:ErrorMessage>Incorrect number</x:ErrorMessage>
                          </x:DataValidation>
                          <x:ConditionalFormatting>
                              <x:Range>R2C1:R3C2</x:Range>
                              <x:Condition><x:Qualifier>Greater</x:Qualifier><x:Value1>50</x:Value1>
                                  <x:Format Style="color:red;font-weight:700;background:yellow"/>
                              </x:Condition>
                          </x:ConditionalFormatting>
                      </ss:Worksheet>
                  </ss:Workbook>
        Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Dim openOptions As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .OpenXmlLegacyHeaderFooterCulture = Globalization.CultureInfo.GetCultureInfo("de-DE")
            }
            Using workbook As New OpenXmlExcelDataOperations(Encoding.UTF8.GetBytes(xml.ToString(System.Xml.Linq.SaveOptions.DisableFormatting)), openOptions)
                Assert.That(workbook.LookupCellValue(Of String)("Layout", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("Bold plain"))
                workbook.SaveCopyAs(path, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using document = SpreadsheetDocument.Open(path, False)
                Dim part = document.WorkbookPart.WorksheetParts.Single()
                Dim sheet = part.Worksheet
                Assert.That(part.WorksheetCommentsPart.Comments.InnerText, Does.Contain("Test author").And.Contain("Note text"))
                Assert.That(part.VmlDrawingParts.Count(), [Is].EqualTo(1))
                Assert.That(part.HyperlinkRelationships.Single().Uri.AbsoluteUri, [Is].EqualTo("https://example.invalid/"))
                Dim validation = sheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.DataValidation)().Single()
                Assert.That(validation.Formula1.Text, [Is].EqualTo("1"))
                Assert.That(validation.Formula2.Text, [Is].EqualTo("100"))
                Dim conditional = sheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.ConditionalFormattingRule)().Single()
                Assert.That(conditional.InnerText, [Is].EqualTo("50"))
                Dim header = sheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.HeaderFooter)().OddHeader.InnerText
                Assert.That(header, [Is].EqualTo("&CPage &P/&N &&"))
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <Test>
    Public Sub FlatOpcImportUsesTheSameWorkbookReadPath()
        Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using source As New OpenXmlExcelDataOperations(path, OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
                source.WriteCellValue("Sheet1", 0, 0, 73)
                source.Save()
            End Using
            Using document = SpreadsheetDocument.Open(path, False)
                Dim bytes = Encoding.Unicode.GetBytes(document.ToFlatOpcDocument().ToString())
                Using workbook As New OpenXmlExcelDataOperations(bytes, Options)
                    Assert.That(workbook.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(73))
                End Using
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <Test>
    Public Sub StrictPackagePreservesCellAndFormulaValuesWhenSaved()
        Const transitional As String = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        Const strict As String = "http://purl.oclc.org/ooxml/spreadsheetml/main"
        Const officeRelationships As String = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        Const strictRelationships As String = "http://purl.oclc.org/ooxml/officeDocument/relationships"
        Dim input = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Dim result = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using source As New OpenXmlExcelDataOperations(input, OpenMode.CreateFile,
                    New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableCalculationEngine = False})
                source.WriteCellValue("Sheet1", 0, 0, 21)
                source.WriteCellFormula("Sheet1", 0, 1, "A1*2", False)
                source.Save(recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using archive = ZipFile.Open(input, ZipArchiveMode.Update)
                For Each entry In archive.Entries.Where(Function(item) item.Name.EndsWith(".xml", StringComparison.Ordinal) OrElse
                                                         item.Name.EndsWith(".rels", StringComparison.Ordinal))
                    Using content = entry.Open()
                        Dim markup As String
                        Using reader As New StreamReader(content, Encoding.UTF8, True, 1024, leaveOpen:=True)
                            markup = reader.ReadToEnd().Replace(transitional, strict).Replace(officeRelationships, strictRelationships)
                        End Using
                        content.Position = 0
                        content.SetLength(0)
                        Using writer As New StreamWriter(content, New UTF8Encoding(False))
                            writer.Write(markup)
                        End Using
                    End Using
                Next
            End Using
            Using workbook As New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, Options)
                Assert.That(workbook.LookupCellValue(Of Double)("Sheet1", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42))
                workbook.WriteCellValue("Sheet1", 0, 0, 37)
                workbook.SaveCopyAs(result, recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using saved As New OpenXmlExcelDataOperations(result, OpenMode.OpenExistingFile, Options)
                Assert.That(saved.LookupCellValue(Of Double)("Sheet1", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(74))
            End Using
        Finally
            File.Delete(result)
            File.Delete(input)
        End Try
    End Sub

    <Test>
    Public Sub XlamIsSavedAndReopenedAsAddIn()
        Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlam")
        Try
            Using created As New OpenXmlExcelDataOperations(path, OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
                created.WriteCellValue("Sheet1", 0, 0, 73)
                created.Save()
            End Using
            Using document = SpreadsheetDocument.Open(path, False)
                Assert.That(document.DocumentType, [Is].EqualTo(SpreadsheetDocumentType.AddIn))
            End Using
            Using read As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, Options)
                Assert.That(read.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(73))
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

End Class
