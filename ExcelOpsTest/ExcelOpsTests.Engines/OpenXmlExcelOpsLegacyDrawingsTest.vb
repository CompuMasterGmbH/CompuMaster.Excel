Imports System.IO
Imports System.Text
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework
Imports OfficeExcel = DocumentFormat.OpenXml.Office.Excel
Imports Excel2010 = DocumentFormat.OpenXml.Office2010.Excel

Partial Public Class OpenXmlExcelOpsTest

    Private Shared ReadOnly TargetHeaderImage As Byte() =
        Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNg+M8AAAICAQCLrNl+AAAAAElFTkSuQmCC")

    <Test>
    Public Sub WorksheetTransfer_OpenXmlCopiesContentWithPrintHeaderAndManualPageBreaks()
        Dim input = Path.Combine(_directory, "print-source.xlsx")
        Dim targetPath = Path.Combine(_directory, "print-target.xlsx")
        Dim output = Path.Combine(_directory, "print-copy.xlsx")
        CreatePrintHeaderWorkbook(input, source:=True)
        CreatePrintHeaderWorkbook(targetPath, source:=False)
        Dim sourceHash = HashFile(input)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Using source As New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, options),
              target As New OpenXmlExcelDataOperations(targetPath, OpenMode.OpenExistingFile, options)
            source.CopySheetContent("Report", target, "Report", CopySheetOption.TargetSheetMightExist)
            Assert.That(source.HasUnsavedChanges, [Is].False)
            target.RecalculateAll()
            target.SaveCopyAs(output, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        Using saved As New OpenXmlExcelDataOperations(output, OpenMode.OpenExistingFile, options)
            Const cached As FormulaCalculationMode = FormulaCalculationMode.UseCachedValueOnly
            Assert.That(saved.LookupCellValue(Of Integer)("Report", 0, 0, cached), [Is].EqualTo(21))
            Assert.That(saved.LookupCellFormula("Report", 1, 0), [Is].EqualTo("$A1+A$1"))
            Assert.That(saved.LookupCellValue(Of Integer)("Report", 1, 0, cached), [Is].EqualTo(42))
            Assert.That(saved.LookupCellFormat("Report", 0, 0), [Is].EqualTo("0.00 ""source"""))
            Assert.That(saved.LookupCellValueAsObject("Report", 9, 0, cached), [Is].Null)
        End Using
        Assert.That(HashFile(input), [Is].EqualTo(sourceHash))
        AssertPrintHeaderLayout(targetPath, output, "Report")
    End Sub

    <Test>
    Public Sub WorksheetTransfer_OpenXmlBindsCopiedContentToRenamedSheetsAfterRemovingTheSource()
        Dim input = Path.Combine(_directory, "mapped-source.xlsx")
        Dim template = Path.Combine(_directory, "mapped-template.xlsx")
        Dim output = Path.Combine(_directory, "mapped-result.xlsx")
        CreatePrintHeaderWorkbook(input, source:=True,
            configure:=Sub(package)
                           Dim report = package.Workbook.Worksheets("Report")
                           report.Cells("A2").Formula = "Inputs!$B$1*2"
                           report.Cells("A3").Formula = "YEAR(Inputs!$A$1)"
                           report.Cells("A4").Formula = "Report!$A$1"
                           report.Cells("A5").Formula = "A1+N(""Inputs!B1"")"
                           Dim rates = package.Workbook.Worksheets.Add("Inputs")
                           rates.Cells("A1").Value = New DateTime(2026, 12, 31)
                           rates.Cells("B1").Value = 21
                       End Sub)
        Using document = SpreadsheetDocument.Open(input, True)
            Dim report = LegacyPrintWorksheetPart(document.WorkbookPart, "Report").Worksheet
            report.AddChild(New ConditionalFormatting(New ConditionalFormattingRule(New Formula("Inputs!$B$1>0")) With {
                .Type = ConditionalFormatValues.Expression, .Priority = 1
            }) With {.SequenceOfReferences = New DocumentFormat.OpenXml.ListValue(Of DocumentFormat.OpenXml.StringValue) With {.InnerText = "A2"}})
        End Using
        CreatePrintHeaderWorkbook(template, source:=False, sheetName:="Copied Report",
            configure:=Sub(package)
                           package.Workbook.Worksheets.Add("Inputs").Cells("B1").Value = 999
                           package.Workbook.Worksheets.Add("Report").Cells("A1").Value = 888
                       End Sub)
        Dim map As New Dictionary(Of String, String) From {{"inputs", "Rates (2)"}, {"REPORT", "Copied Report"}}
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached As FormulaCalculationMode = FormulaCalculationMode.UseCachedValueOnly
        Using source As New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, options),
              target As New OpenXmlExcelDataOperations(template, OpenMode.OpenExistingFile, options)
            source.CopySheetContent("Report", target, "Copied Report", CopySheetOption.TargetSheetMustExist, map)
            Assert.That(target.LookupCellFormula("Copied Report", 1, 0), [Is].EqualTo("'Rates (2)'!$B$1*2"))
            source.CopySheetContent("Inputs", target, "Rates (2)", CopySheetOption.TargetSheetMustNotExist, map)
            target.RecalculateAll()
            Assert.That(target.LookupCellValue(Of Integer)("Copied Report", 1, 0, cached), [Is].EqualTo(42))
            Assert.That(target.LookupCellValue(Of Integer)("Copied Report", 2, 0, cached), [Is].EqualTo(2026))
            target.SaveCopyAs(output, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        File.Delete(input)
        Assert.That(File.Exists(input), [Is].False)
        Using target As New OpenXmlExcelDataOperations(output, OpenMode.OpenExistingFile, options)
            target.WriteCellValue("Rates (2)", 0, 0, New DateTime(2027, 1, 1))
            target.WriteCellValue("Rates (2)", 0, 1, 25)
            target.RecalculateAll()
            Assert.That(target.LookupCellValue(Of Integer)("Copied Report", 1, 0, cached), [Is].EqualTo(50))
            Assert.That(target.LookupCellValue(Of Integer)("Copied Report", 2, 0, cached), [Is].EqualTo(2027))
            Assert.That(target.LookupCellFormula("Copied Report", 3, 0), [Is].EqualTo("'Copied Report'!$A$1"))
            Assert.That(target.LookupCellValue(Of Integer)("Copied Report", 3, 0, cached), [Is].EqualTo(21))
            Assert.That(target.LookupCellFormula("Copied Report", 4, 0), [Is].EqualTo("A1+N(""Inputs!B1"")"))
            Assert.That(target.LookupCellValue(Of Integer)("Inputs", 0, 1, cached), [Is].EqualTo(999))
            Assert.That(target.LookupCellValue(Of Integer)("Report", 0, 0, cached), [Is].EqualTo(888))
        End Using
        Using saved = SpreadsheetDocument.Open(output, False)
            Dim book = saved.WorkbookPart
            Assert.That(book.ExternalWorkbookParts, [Is].Empty)
            Dim worksheet = LegacyPrintWorksheetPart(book, "Copied Report").Worksheet
            Assert.That(worksheet.Descendants(Of Formula)().Single().Text, [Is].EqualTo("'Rates (2)'!$B$1>0"))
        End Using
        AssertPrintHeaderLayout(template, output, "Copied Report")
    End Sub

    <TestCase("Inputs!A1", "destination mapping")>
    <TestCase("INDIRECT(""Inputs!A1"")", "INDIRECT")>
    <TestCase("WorkbookRate+1", "defined-name operand")>
    <TestCase("SUM(Report:Inputs!A1)", "references supported")>
    Public Sub WorksheetTransfer_OpenXmlRejectsUnsupportedMappedReferencesBeforeReplacingContent(formula As String, message As String)
        Dim input = Path.Combine(_directory, "unsupported-mapping-source.xlsx")
        Dim template = Path.Combine(_directory, "unsupported-mapping-target.xlsx")
        CreatePrintHeaderWorkbook(input, source:=True,
            configure:=Sub(package)
                           package.Workbook.Worksheets.Add("Inputs")
                           package.Workbook.Worksheets("Report").Cells("A2").Formula = formula
                       End Sub)
        CreatePrintHeaderWorkbook(template, source:=False)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
        Using source As New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, options),
              target As New OpenXmlExcelDataOperations(template, OpenMode.OpenExistingFile, options)
            Dim map As New Dictionary(Of String, String)()
            Assert.That(Sub() source.CopySheetContent("Report", target, "Report", CopySheetOption.TargetSheetMustExist, map),
                        Throws.TypeOf(Of NotSupportedException)().With.Message.Contains(message))
            Assert.That(source.HasUnsavedChanges, [Is].False)
            Assert.That(target.HasUnsavedChanges, [Is].False)
            Assert.That(target.LookupCellValue(Of Integer)("Report", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(99))
        End Using
    End Sub

    Private Shared Sub AssertPrintHeaderLayout(targetPath As String, output As String, sheetName As String)
        Using template = SpreadsheetDocument.Open(targetPath, False), saved = SpreadsheetDocument.Open(output, False)
            Dim original = LegacyPrintWorksheetPart(template.WorkbookPart, sheetName)
            Dim result = LegacyPrintWorksheetPart(saved.WorkbookPart, sheetName)
            For Each setting In {"pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "legacyDrawingHF"}
                Assert.That(result.Worksheet.ChildElements.Single(Function(child) child.LocalName = setting).OuterXml,
                            [Is].EqualTo(original.Worksheet.ChildElements.Single(Function(child) child.LocalName = setting).OuterXml), setting)
            Next
            Assert.That(saved.WorkbookPart.Workbook.DefinedNames.OuterXml,
                        [Is].EqualTo(template.WorkbookPart.Workbook.DefinedNames.OuterXml))
            Dim vml = result.VmlDrawingParts.Single()
            Assert.That(ReadBytes(vml.GetStream()), [Is].EqualTo(ReadBytes(original.VmlDrawingParts.Single().GetStream())))
            Assert.That(ReadBytes(vml.ImageParts.Single().GetStream()), [Is].EqualTo(TargetHeaderImage))
        End Using
    End Sub

    Private Shared Function LegacyPrintWorksheetPart(book As WorkbookPart, sheetName As String) As WorksheetPart
        Dim sheet = book.Workbook.Sheets.Elements(Of Sheet)().Single(Function(item) item.Name.Value = sheetName)
        Return DirectCast(book.GetPartById(sheet.Id.Value), WorksheetPart)
    End Function

    <TestCase("Report")>
    <TestCase("New report")>
    Public Sub WorksheetTransfer_OpenXmlRejectsArrayFormulaWithPrintHeaderWithoutChangingEitherWorkbook(targetName As String)
        Dim input = Path.Combine(_directory, "print-array-source.xlsx")
        Dim targetPath = Path.Combine(_directory, "print-array-target.xlsx")
        CreatePrintHeaderWorkbook(input, source:=True)
        CreatePrintHeaderWorkbook(targetPath, source:=False)
        Using document = SpreadsheetDocument.Open(input, True)
            Dim formula = document.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants(Of CellFormula)().Single()
            formula.FormulaType = CellFormulaValues.Array
            formula.Reference = "A2"
        End Using
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
        Using source As New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, options),
              target As New OpenXmlExcelDataOperations(targetPath, OpenMode.OpenExistingFile, options)
            Assert.That(Sub() source.CopySheetContent("Report", target, targetName, CopySheetOption.TargetSheetMightExist),
                        Throws.TypeOf(Of NotSupportedException)().With.Message.Contains("array"))
            Assert.That(source.HasUnsavedChanges, [Is].False)
            Assert.That(target.HasUnsavedChanges, [Is].False)
            Assert.That(target.SheetNames(), [Is].EqualTo({"Report"}))
            Assert.That(target.LookupCellValue(Of Integer)("Report", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(99))
        End Using
    End Sub

    Private Shared Sub CreatePrintHeaderWorkbook(path As String, source As Boolean, Optional sheetName As String = "Report",
                                                 Optional configure As Action(Of CompuMaster.Epplus4.ExcelPackage) = Nothing)
        Using package As New CompuMaster.Epplus4.ExcelPackage(New FileInfo(path))
            Dim sheet = package.Workbook.Worksheets.Add(sheetName)
            sheet.Cells("A1").Value = If(source, 21, 99)
            sheet.Cells("A1").Style.Numberformat.Format = If(source, "0.00 ""source""", "0.0 ""target""")
            If source Then
                sheet.Cells("A2").Formula = "$A1+A$1"
            Else
                sheet.Cells("A10").Value = "Previous content"
            End If
            sheet.PrinterSettings.PrintArea = sheet.Cells(If(source, "A1:D40", "A1:H50"))
            configure?.Invoke(package)
            package.Save()
        End Using
        Using document = SpreadsheetDocument.Open(path, True)
            Dim part = LegacyPrintWorksheetPart(document.WorkbookPart, sheetName)
            Dim worksheet = part.Worksheet
            worksheet.AddChild(New PageMargins With {
                .Left = If(source, 1.0, 0.5), .Right = 0.5, .Top = 0.75, .Bottom = 0.75, .Header = 0.3, .Footer = 0.3
            })
            worksheet.AddChild(New PageSetup With {.Orientation = If(source, OrientationValues.Portrait, OrientationValues.Landscape)})
            worksheet.AddChild(New HeaderFooter(New OddHeader(If(source, "&CSource &G", "&CTarget &G"))))
            worksheet.AddChild(New RowBreaks(
                New Break With {.Id = If(source, 5UI, 7UI), .Min = 0UI, .Max = 16383UI, .ManualPageBreak = True}
            ) With {.Count = 1UI, .ManualBreakCount = 1UI})
            worksheet.AddChild(New ColumnBreaks(
                New Break With {.Id = If(source, 2UI, 3UI), .Min = 0UI, .Max = 1048575UI, .ManualPageBreak = True}
            ) With {.Count = 1UI, .ManualBreakCount = 1UI})
            Dim drawing = part.AddNewPart(Of VmlDrawingPart)(If(source, "rIdSourceHeader", "rIdTargetHeader"))
            Dim vml = "<xml xmlns:v=""urn:schemas-microsoft-com:vml"" xmlns:o=""urn:schemas-microsoft-com:office:office"">" &
                "<v:shape id=""CH"" style=""width:12pt;height:12pt""><v:imagedata o:relid=""rId1""/></v:shape></xml>"
            Using drawingData As New MemoryStream(Encoding.UTF8.GetBytes(vml)),
                  imageData As New MemoryStream(If(source, ImageBytes, TargetHeaderImage))
                drawing.FeedData(drawingData)
                drawing.AddImagePart(ImagePartType.Png, "rId1").FeedData(imageData)
            End Using
            worksheet.AddChild(New LegacyDrawingHeaderFooter With {.Id = part.GetIdOfPart(drawing)})
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub AllowsRemovingAnotherSheetAndCopiesWorksheetWithLegacyNotesAndHeaderImage(contentOnly As Boolean)
        Dim input = Path.Combine(_directory, "notes.xlsx")
        Dim output = Path.Combine(_directory, "notes-copy.xlsx")
        CreateStructuralWorkbook(input, {ValueCell("A1", 1)}, {ValueCell("A1", 2)})
        Dim noteDrawing = LegacyNotesVml("Note")
        Dim headerDrawing = Encoding.UTF8.GetBytes(
            "<xml xmlns:v=""urn:schemas-microsoft-com:vml"" xmlns:o=""urn:schemas-microsoft-com:office:office""><v:shape id=""LH""><v:imagedata o:relid=""rId1""/></v:shape></xml>")
        Using document = SpreadsheetDocument.Open(input, True)
            Dim sheet = document.WorkbookPart.WorksheetParts.First()
            Dim notes = sheet.AddNewPart(Of WorksheetCommentsPart)()
            notes.Comments = New Comments(New Authors(New Author("Test author")),
                New CommentList(New Comment(New CommentText(New Text("A note"))) With {.Reference = "A1", .AuthorId = 0UI}))
            Dim vml = sheet.AddNewPart(Of VmlDrawingPart)()
            vml.FeedData(New MemoryStream(noteDrawing))
            sheet.Worksheet.AddChild(New LegacyDrawing With {.Id = sheet.GetIdOfPart(vml)})

            Dim header = sheet.AddNewPart(Of VmlDrawingPart)()
            header.FeedData(New MemoryStream(headerDrawing))
            Dim image = header.AddImagePart(ImagePartType.Png, "rId1")
            image.FeedData(New MemoryStream(ImageBytes))
            sheet.Worksheet.AddChild(New HeaderFooter(New OddHeader("&L&G")))
            sheet.Worksheet.AddChild(New LegacyDrawingHeaderFooter With {.Id = sheet.GetIdOfPart(header)})
        End Using

        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
        Using source As New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, options),
            target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            Assert.Throws(Of NotSupportedException)(Sub() source.AddRow(DataSheet, 0, 1, True))
            source.RemoveSheet("Check")
            source.RenameWorksheet(DataSheet, "Report", True)
            If contentOnly Then
                target.AddSheet("Report")
                source.CopySheetContent("Report", target, "Report", CopySheetOption.TargetSheetMustExist)
            Else
                source.CopySheet("Report", target, CopyWorksheetFormulaMode.PreserveFormulas)
            End If
            target.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
            If contentOnly Then
                target.ClearSheet("Report")
                target.SaveCopyAs(Path.Combine(_directory, "notes-cleared.xlsx"), SaveOptionsForDisabledCalculationEngines.NoReset)
            End If
        End Using

        Using saved = SpreadsheetDocument.Open(output, False)
            Dim item = saved.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().Single(Function(itemToCheck) itemToCheck.Name.Value = "Report")
            Dim sheet = DirectCast(saved.WorkbookPart.GetPartById(item.Id.Value), WorksheetPart)
            Assert.That(sheet.WorksheetCommentsPart.Comments.GetFirstChild(Of CommentList)().GetFirstChild(Of Comment)().InnerText, [Is].EqualTo("A note"))
            Dim vml = sheet.GetPartById(sheet.Worksheet.GetFirstChild(Of LegacyDrawing)().Id.Value)
            Assert.That(ReadBytes(vml.GetStream()), [Is].EqualTo(noteDrawing))
            Dim headerReference = sheet.Worksheet.GetFirstChild(Of LegacyDrawingHeaderFooter)()
            If contentOnly Then
                Assert.That(headerReference, [Is].Null, "Copying cells leaves page headers with their workbook.")
            Else
                Dim header = sheet.GetPartById(headerReference.Id.Value)
                Assert.That(ReadBytes(header.GetStream()), [Is].EqualTo(headerDrawing))
                Assert.That(ReadBytes(header.GetPartById("rId1").GetStream()), [Is].EqualTo(ImageBytes))
            End If
        End Using
        If contentOnly Then
            Using saved = SpreadsheetDocument.Open(Path.Combine(_directory, "notes-cleared.xlsx"), False)
                Dim report = saved.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().Single(Function(item) item.Name.Value = "Report")
                Dim sheet = DirectCast(saved.WorkbookPart.GetPartById(report.Id.Value), WorksheetPart)
                Assert.That(sheet.Worksheet.GetFirstChild(Of LegacyDrawing)(), [Is].Null)
                Assert.That(sheet.WorksheetCommentsPart, [Is].Null)
                Assert.That(sheet.VmlDrawingParts, [Is].Empty)
            End Using
        End If
    End Sub

    <Test>
    Public Sub ContinuesToRejectLegacyControlsDuringStructuralEdits()
        Dim input = Path.Combine(_directory, "control.xlsx")
        CreateStructuralWorkbook(input, {ValueCell("A1", 1)}, {ValueCell("A1", 2)})
        Using document = SpreadsheetDocument.Open(input, True)
            Dim sheet = document.WorkbookPart.WorksheetParts.First()
            Dim part = sheet.AddNewPart(Of VmlDrawingPart)()
            part.FeedData(New MemoryStream(LegacyNotesVml("Button")))
            sheet.Worksheet.AddChild(New LegacyDrawing With {.Id = sheet.GetIdOfPart(part)})
        End Using
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
        Using source As New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, options)
            Assert.Throws(Of NotSupportedException)(Sub() source.RemoveSheet("Check"))
        End Using
    End Sub

    <Test>
    Public Sub RemovingSheetPreservesWorksheetConditionalFormattingRulesAndUpdatesTheirReferences()
        Dim input = Path.Combine(_directory, "conditional-format.xlsx")
        Dim output = Path.Combine(_directory, "conditional-format-copied.xlsx")
        CreateStructuralWorkbook(input, {ValueCell("A1", 1)}, {ValueCell("A1", 2)})
        Using document = SpreadsheetDocument.Open(input, True)
            Dim data = DirectCast(document.WorkbookPart.GetPartById("rIdData"), WorksheetPart)
            Dim rules As New ConditionalFormatting(
                New ConditionalFormattingRule(New Formula("A1>0")) With {.Type = ConditionalFormatValues.Expression, .Priority = 1},
                New ConditionalFormattingRule(New Formula("SUM(Check!A1)>0")) With {.Type = ConditionalFormatValues.Expression, .Priority = 2})
            rules.SequenceOfReferences = New DocumentFormat.OpenXml.ListValue(Of DocumentFormat.OpenXml.StringValue) With {.InnerText = "A1:A3"}
            data.Worksheet.AddChild(rules)
            Dim extendedRule As New Excel2010.ConditionalFormattingRule(
                New OfficeExcel.Formula("SUM(Check!A1)>0"), New Excel2010.DifferentialType()) With {
                .Priority = 3, .Id = "{EDAB42D2-B167-4F68-8101-A4FC219DF43B}"
            }
            extendedRule.SetAttribute(New DocumentFormat.OpenXml.OpenXmlAttribute("type", "", "expression"))
            Dim extended As New Excel2010.ConditionalFormatting(extendedRule, New OfficeExcel.ReferenceSequence("A1:A3"))
            Dim entry As New WorksheetExtension(New Excel2010.ConditionalFormattings(extended)) With {
                .Uri = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
            }
            data.Worksheet.AddChild(New WorksheetExtensionList(entry))
        End Using

        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
        Using workbook As New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, options)
            workbook.RemoveSheet("Check")
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        Using saved = SpreadsheetDocument.Open(output, False)
            Dim data = DirectCast(saved.WorkbookPart.GetPartById("rIdData"), WorksheetPart)
            Dim rules = data.Worksheet.GetFirstChild(Of ConditionalFormatting)()
            Assert.That(rules.SequenceOfReferences.InnerText, [Is].EqualTo("A1:A3"))
            Assert.That(rules.Descendants(Of Formula)().Select(Function(rule) rule.Text), [Is].EqualTo({"A1>0", "SUM(#REF!A1)>0"}))
            Assert.That(data.Worksheet.Descendants(Of OfficeExcel.Formula)().Single().Text, [Is].EqualTo("SUM(#REF!A1)>0"))
        End Using
    End Sub

    Private Shared Function LegacyNotesVml(objectType As String) As Byte()
        Return Encoding.UTF8.GetBytes(
            "<xml xmlns:v=""urn:schemas-microsoft-com:vml"" xmlns:x=""urn:schemas-microsoft-com:office:excel"">" &
            "<v:shape id=""Note1""><x:ClientData ObjectType=""" & objectType &
            """><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>")
    End Function

End Class
