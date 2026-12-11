Imports CompuMaster.Epplus4
Imports System.IO
Imports System.IO.Compression
Imports System.Xml
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports NUnit.Framework

Friend Module WorkbookFormatCases
    Private ReadOnly Spreadsheet As XNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    Private Const KeepCaches As SaveOptionsForDisabledCalculationEngines = SaveOptionsForDisabledCalculationEngines.NoReset

    Friend ReadOnly RoundTrips As TestCaseData() = {
        New TestCaseData(".xltx", ".xlsx", "SaveAs", False),
        New TestCaseData(".xlsx", ".xltx", "SaveAs", False),
        New TestCaseData(".xltx", ".xltx", "Save", False),
        New TestCaseData(".xlsx", ".xlsx", "Save", False),
        New TestCaseData(".xlsx", ".XLTX", "SaveCopyAs", False),
        New TestCaseData(".xltm", ".xlsm", "SaveAs", True),
        New TestCaseData(".xlsm", ".xltm", "SaveCopyAs", True),
        New TestCaseData(".xltm", ".xltm", "Save", True),
        New TestCaseData(".xlsm", ".xlsm", "Save", True),
        New TestCaseData(".xlsx", ".xlsm", "SaveAs", False),
        New TestCaseData(".xlsx", ".xltm", "SaveAs", False),
        New TestCaseData(".xltm", ".xltx", "RemoveVbaAndSaveAs", True),
        New TestCaseData(".xlsm", ".xlsx", "RemoveVbaAndSaveAs", True)
    }

    Friend Sub RoundTrip(open As Func(Of String, ExcelDataOperationsOptions, ExcelDataOperationsBase),
                         sourceExtension As String, targetExtension As String, operation As String, hasVba As Boolean,
                         Optional useDefaultContentType As Boolean = False)
        Dim folder = Path.Combine(Path.GetTempPath(), "excel-format-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(folder)
        Try
            Dim source = Path.Combine(folder, "input" & sourceExtension)
            Dim target = If(operation = "Save", source, Path.Combine(folder, "output" & targetExtension))
            CreateWorkbook(source, hasVba, useDefaultContentType:=useDefaultContentType)
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
                .DisableInitialCalculation = True
            }
            Dim workbook = open(source, options)
            Try
                Assert.That(workbook.HasVbaProject, [Is].EqualTo(hasVba))
                workbook.WriteCellValue("Data", 0, 1, 23)
                Select Case operation
                    Case "Save"
                        workbook.Save(False, KeepCaches)
                    Case "SaveCopyAs"
                        workbook.SaveCopyAs(target, False, KeepCaches)
                        Assert.That(workbook.FilePath, [Is].EqualTo(source))
                        workbook.WriteCellValue("Data", 0, 1, 24)
                        workbook.Save(False, KeepCaches)
                    Case "RemoveVbaAndSaveAs"
                        If Not TypeOf workbook Is OpenXmlExcelDataOperations Then
                            Assert.Throws(Of NotSupportedException)(Sub() workbook.SaveAs(target, False, KeepCaches))
                            Assert.That(File.Exists(target), [Is].False)
                            workbook.RemoveVbaProject()
                        End If
                        workbook.SaveAs(target, False, KeepCaches)
                    Case Else
                        workbook.SaveAs(target, False, KeepCaches)
                End Select
            Finally
                workbook.Close()
            End Try

            Dim expectedVba = hasVba AndAlso operation <> "RemoveVbaAndSaveAs"
            Using document = SpreadsheetDocument.Open(target, False)
                Assert.That(document.DocumentType, [Is].EqualTo(DocumentType(targetExtension)))
                Assert.That(document.WorkbookPart.VbaProjectPart IsNot Nothing, [Is].EqualTo(expectedVba))
                If expectedVba Then
                    Using project = document.WorkbookPart.VbaProjectPart.GetStream()
                        Assert.That(project.Length, [Is].GreaterThan(0))
                    End Using
                End If
            End Using

            Dim reopened = open(target, options)
            Try
                Assert.That(reopened.HasVbaProject, [Is].EqualTo(expectedVba))
                Assert.That(reopened.LookupCellValue(Of String)("Data", 0, 0, FormulaCalculationMode.EngineDefault), [Is].EqualTo("Original"))
                Assert.That(reopened.LookupCellValue(Of Integer)("Data", 0, 1, FormulaCalculationMode.EngineDefault), [Is].EqualTo(23))
            Finally
                reopened.Close()
            End Try
            If operation = "SaveCopyAs" Then
                Using document = SpreadsheetDocument.Open(source, False)
                    Assert.That(document.DocumentType, [Is].EqualTo(DocumentType(sourceExtension)))
                End Using
                Dim original = open(source, options)
                Try
                    Assert.That(original.LookupCellValue(Of Integer)("Data", 0, 1, FormulaCalculationMode.EngineDefault), [Is].EqualTo(24))
                Finally
                    original.Close()
                End Try
            End If
        Finally
            Directory.Delete(folder, recursive:=True)
        End Try
    End Sub

    Friend Sub RejectUnsupportedFormat(open As Func(Of String, ExcelDataOperationsOptions, ExcelDataOperationsBase))
        Dim folder = Path.Combine(Path.GetTempPath(), "excel-unsupported-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(folder)
        Try
            Dim source = Path.Combine(folder, "input.xlsx")
            Dim target = Path.Combine(folder, "output.unsupported")
            CreateWorkbook(source, False)
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
            Dim workbook = open(source, options)
            Try
                Assert.Throws(Of NotSupportedException)(Sub() workbook.SaveAs(target, False, KeepCaches))
                Assert.That(File.Exists(target), [Is].False)
                Assert.That(workbook.FilePath, [Is].EqualTo(source))
            Finally
                workbook.Close()
            End Try
        Finally
            Directory.Delete(folder, recursive:=True)
        End Try
    End Sub

    Friend Sub LegacyFormatRoundTrip(open As Func(Of String, ExcelDataOperationsOptions, ExcelDataOperationsBase), extension As String)
        Dim folder = Path.Combine(Path.GetTempPath(), "excel-binary-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(folder)
        Try
            Dim source = Path.Combine(folder, "input.xlsx")
            Dim target = Path.Combine(folder, "output" & extension)
            CreateWorkbook(source, False)
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
            Dim workbook = open(source, options)
            Try
                workbook.SaveAs(target, False, KeepCaches)
            Finally
                workbook.Close()
            End Try

            Select Case extension
                Case ".xls", ".xlt"
                    Using input As New FileStream(target, FileMode.Open, FileAccess.Read), reader As New BinaryReader(input)
                        Assert.That(reader.ReadBytes(8), [Is].EqualTo(New Byte() {&HD0, &HCF, &H11, &HE0, &HA1, &HB1, &H1A, &HE1}))
                    End Using
                Case Else
                    Using archive As ZipArchive = ZipFile.OpenRead(target)
                        If extension = ".xlsb" Then
                            Assert.That(archive.GetEntry("xl/workbook.bin"), [Is].Not.Null)
                            Using input = archive.GetEntry("[Content_Types].xml").Open()
                                Assert.That(XDocument.Load(input).Root.Elements().Any(
                                    Function(element) CStr(element.Attribute("ContentType")) = "application/vnd.ms-excel.sheet.binary.macroEnabled.main"))
                            End Using
                        Else
                            Dim manifest As XNamespace = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"
                            Using input = archive.GetEntry("META-INF/manifest.xml").Open()
                                Dim packageType = XDocument.Load(input).Root.Elements(manifest + "file-entry").
                                    Single(Function(entry) CStr(entry.Attribute(manifest + "full-path")) = "/")
                                Assert.That(CStr(packageType.Attribute(manifest + "media-type")),
                                            [Is].EqualTo("application/vnd.oasis.opendocument.spreadsheet"))
                            End Using
                        End If
                    End Using
            End Select

            Dim reopened = open(target, options)
            Try
                Assert.That(reopened.LookupCellValue(Of String)("Data", 0, 0, FormulaCalculationMode.EngineDefault), [Is].EqualTo("Original"))
                If extension = ".xlt" Then
                    Dim native = DirectCast(reopened, MsExcelDataOperations).Workbook
                    Assert.That(native.FileFormat, [Is].EqualTo(Microsoft.Office.Interop.Excel.XlFileFormat.xlTemplate))
                End If
            Finally
                reopened.Close()
            End Try
        Finally
            Directory.Delete(folder, recursive:=True)
        End Try
    End Sub

    Friend Sub EncryptedTemplateRoundTrip(open As Func(Of String, ExcelDataOperationsOptions, ExcelDataOperationsBase),
                                         destinationExtension As String, Optional hasVba As Boolean = False)
        Dim folder = Path.Combine(Path.GetTempPath(), "excel-encrypted-format-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(folder)
        Try
            Const password As String = "fixture-password"
            Dim source = Path.Combine(folder, If(hasVba, "input.xlsm", "input.xlsx"))
            Dim target = Path.Combine(folder, "output" & destinationExtension)
            CreateWorkbook(source, hasVba)
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
                .DisableInitialCalculation = True
            }
            Dim workbook = open(source, options)
            Try
                workbook.PasswordForOpening = password
                Dim cacheOption = If(TypeOf workbook Is MsExcelDataOperations, KeepCaches,
                    SaveOptionsForDisabledCalculationEngines.AlwaysResetCalculatedValuesForForcedCellRecalculation)
                workbook.SaveAs(target, False, cacheOption)
            Finally
                workbook.Close()
            End Try
            Using encrypted = File.OpenRead(target),
                  decrypted = OfficeOpenXml.ExcelEncryption.DecryptPackage(encrypted, password),
                  document = SpreadsheetDocument.Open(decrypted, False)
                Assert.That(document.DocumentType, [Is].EqualTo(DocumentType(destinationExtension)))
                Assert.That(document.WorkbookPart.VbaProjectPart IsNot Nothing, [Is].EqualTo(hasVba))
            End Using
            options.PasswordForOpening = password
            Dim reopened = open(target, options)
            Try
                Assert.That(reopened.HasVbaProject, [Is].EqualTo(hasVba))
                Assert.That(reopened.LookupCellValue(Of String)("Data", 0, 0, FormulaCalculationMode.EngineDefault), [Is].EqualTo("Original"))
                reopened.Save(False, KeepCaches)
            Finally
                reopened.Close()
            End Try
        Finally
            Directory.Delete(folder, recursive:=True)
        End Try
    End Sub

    Friend Sub CreateWorkbook(path As String, hasVba As Boolean, Optional prefix As String = Nothing, Optional useDefaultContentType As Boolean = False)
        Using package As New CompuMaster.Epplus4.ExcelPackage()
            Dim sheet = package.Workbook.Worksheets.Add("Data")
            sheet.Cells("A1").Value = "Original"
            sheet.Cells("A2").Value = 41
            sheet.Cells("A3").Formula = "A2+1"
            package.Workbook.Calculate()
            If hasVba Then
                package.Workbook.CreateVBAProject()
                package.Workbook.VbaProject.Modules.AddModule("Fixture").Code = "Public Sub NoOp()" & vbCrLf & "End Sub"
            End If
            Using output = File.Create(path)
                package.SaveAs(output)
            End Using
        End Using
        ' Adjust the fixture without passing through an engine under test.
        Using archive = ZipFile.Open(path, ZipArchiveMode.Update)
            Dim types = archive.GetEntry("[Content_Types].xml")
            Dim manifest As XDocument
            Using input = types.Open()
                manifest = XDocument.Load(input)
            End Using
            Dim workbookType = manifest.Root.Elements().Single(Function(element) CStr(element.Attribute("PartName")) = "/xl/workbook.xml")
            Select Case IO.Path.GetExtension(path)
                Case ".xltx"
                    Const templateType As String = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"
                    If useDefaultContentType Then
                        Dim xmlDefault = manifest.Root.Elements().Single(Function(element) CStr(element.Attribute("Extension")) = "xml")
                        xmlDefault.SetAttributeValue("ContentType", templateType)
                        workbookType.Remove()
                    Else
                        workbookType.SetAttributeValue("ContentType", templateType)
                    End If
                Case ".xlsm"
                    workbookType.SetAttributeValue("ContentType", "application/vnd.ms-excel.sheet.macroEnabled.main+xml")
                Case ".xltm"
                    workbookType.SetAttributeValue("ContentType", "application/vnd.ms-excel.template.macroEnabled.main+xml")
            End Select
            types.Delete()
            Using output = archive.CreateEntry("[Content_Types].xml").Open()
                manifest.Save(output)
            End Using

            If prefix IsNot Nothing Then
                Dim part = archive.GetEntry("xl/worksheets/sheet1.xml")
                Dim xml As New XmlDocument()
                Using input = part.Open()
                    xml.Load(input)
                End Using
                Dim root = xml.DocumentElement
                root.RemoveAttribute("xmlns")
                root.SetAttribute("xmlns:" & prefix, Spreadsheet.NamespaceName)
                For Each element As XmlElement In xml.GetElementsByTagName("*", Spreadsheet.NamespaceName)
                    element.Prefix = prefix
                Next
                Dim partName = part.FullName
                part.Delete()
                Using output = archive.CreateEntry(partName).Open()
                    xml.Save(output)
                End Using
            End If
        End Using
    End Sub

    Private Function DocumentType(extension As String) As SpreadsheetDocumentType
        Select Case extension.ToLowerInvariant()
            Case ".xlsx"
                Return SpreadsheetDocumentType.Workbook
            Case ".xltx"
                Return SpreadsheetDocumentType.Template
            Case ".xlsm"
                Return SpreadsheetDocumentType.MacroEnabledWorkbook
            Case ".xltm"
                Return SpreadsheetDocumentType.MacroEnabledTemplate
            Case Else
                Throw New ArgumentOutOfRangeException(NameOf(extension))
        End Select
    End Function
End Module
