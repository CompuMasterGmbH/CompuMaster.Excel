Imports System.IO
Imports System.IO.Compression
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports Operations = CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase

Friend Module WorkbookCustomPropertyCases

    Friend Const PropertyFixture As String = "CustomWorkbookPropertiesOnly.xlsx"
    Private Const CultureProperty As String = "Sample.Culture"
    Private Const NewProperty As String = "Sample.O'Brien"
    Private ReadOnly OtherNames As String() = {"Sample.Count", "Sample.Label", "Sample.Ratio", "Sample.Ready"}

    Friend Sub VerifyCustomPropertyRoundTrip(openFirst As Func(Of String, Operations), openSecond As Func(Of String, Operations),
                                             Optional allowSpireEvaluationSheet As Boolean = False)
        Dim fixture = TestEnvironment.FullPathOfExistingTestFile("test_data", PropertyFixture)
        Dim folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "WorkbookProperties-" & Guid.NewGuid().ToString("N"))).FullName
        Dim worksheetEdit = Path.Combine(folder, "worksheet-edit.xlsx")
        Dim firstCopy = Path.Combine(folder, "first.xlsx")
        Dim secondCopy = Path.Combine(folder, "second.xlsx")
        Dim workbook As Operations = Nothing
        Try
            workbook = openFirst(fixture)
            AssertProperties(workbook, String.Empty, hasNewProperty:=False, allowSpireEvaluationSheet:=allowSpireEvaluationSheet)
            workbook.WriteCellValue("Data", 1, 0, "New cell")
            workbook.SaveAs(worksheetEdit, False, Operations.SaveOptionsForDisabledCalculationEngines.NoReset)
            Assert.That(StoredProperties(worksheetEdit), [Is].EquivalentTo(StoredProperties(fixture)))
            workbook.SetCustomPropertyValue("sample.culture", "de-DE")
            workbook.SetCustomPropertyValue(NewProperty, String.Empty)
            workbook.SaveAs(firstCopy, False, Operations.SaveOptionsForDisabledCalculationEngines.NoReset)
            workbook.Close()
            Assert.That(StoredProperties(firstCopy, onlyUnchanged:=True), [Is].EquivalentTo(StoredProperties(fixture, onlyUnchanged:=True)))

            workbook = openSecond(firstCopy)
            AssertProperties(workbook, "de-DE", hasNewProperty:=True, allowSpireEvaluationSheet:=allowSpireEvaluationSheet)
            Assert.That(workbook.LookupCellValue(Of String)("Data", 1, 0, FormulaCalculationMode.EngineDefault), [Is].EqualTo("New cell"))
            workbook.SetCustomPropertyValue(CultureProperty, String.Empty)
            workbook.SetCustomPropertyValue(NewProperty, "Français")
            workbook.SaveAs(secondCopy, False, Operations.SaveOptionsForDisabledCalculationEngines.NoReset)
            workbook.Close()
            Assert.That(StoredProperties(secondCopy, onlyUnchanged:=True), [Is].EquivalentTo(StoredProperties(fixture, onlyUnchanged:=True)))

            workbook = openFirst(secondCopy)
            Assert.That(workbook.GetCustomPropertyValue(CultureProperty), [Is].EqualTo(String.Empty))
            Assert.That(workbook.GetCustomPropertyValue(NewProperty), [Is].EqualTo("Français"))
            Assert.That(workbook.LookupCellValue(Of String)("Data", 1, 0, FormulaCalculationMode.EngineDefault), [Is].EqualTo("New cell"))
        Finally
            If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
            Directory.Delete(folder, True)
        End Try
    End Sub

    Private Sub AssertProperties(workbook As Operations, expectedCulture As String, hasNewProperty As Boolean, allowSpireEvaluationSheet As Boolean)
        Dim expected = OtherNames.Concat({CultureProperty})
        If hasNewProperty Then expected = expected.Concat({NewProperty})
        Assert.That(workbook.GetCustomPropertyNames(), [Is].EquivalentTo(expected))
        Assert.That(workbook.GetCustomPropertyValue(CultureProperty), [Is].EqualTo(expectedCulture))
        Assert.That(workbook.GetCustomPropertyValue("Sample.Missing"), [Is].Null)
        If hasNewProperty Then Assert.That(workbook.GetCustomPropertyValue(NewProperty), [Is].EqualTo(String.Empty))
        Assert.That(workbook.GetCustomPropertyValue("Sample.Label"), [Is].EqualTo("Synthetic"))
        Assert.That(workbook.GetCustomPropertyValue("Sample.Count"), [Is].EqualTo(7))
        Assert.That(workbook.GetCustomPropertyValue("Sample.Ratio"), [Is].EqualTo(1.25))
        Assert.That(workbook.GetCustomPropertyValue("Sample.Ready"), [Is].EqualTo(True))
        Assert.That(workbook.LookupCellValue(Of String)("Data", 0, 0, FormulaCalculationMode.EngineDefault), [Is].EqualTo("Original cell"))
        Assert.That(workbook.WorkSheetNames().Where(Function(sheet) Not allowSpireEvaluationSheet OrElse sheet <> "Evaluation Warning"),
                    [Is].EqualTo({"Data"}))
    End Sub

    Private Function StoredProperties(path As String, Optional onlyUnchanged As Boolean = False) As String()
        Using package As New ZipArchive(File.OpenRead(path), ZipArchiveMode.Read)
            Dim relation As XElement
            Using relationships = package.GetEntry("_rels/.rels").Open()
                relation = XDocument.Load(relationships).Root.Elements().Single(
                    Function(item) CStr(item.Attribute("Type")).EndsWith("/custom-properties", StringComparison.Ordinal))
            End Using
            Using customProperties = package.GetEntry(CStr(relation.Attribute("Target")).TrimStart("/"c)).Open()
                Return XDocument.Load(customProperties).Root.Elements().Where(
                    Function(item) Not onlyUnchanged OrElse OtherNames.Contains(CStr(item.Attribute("name")))).
                    Select(Function(item) CStr(item.Attribute("name")) & "=" & item.Elements().Single().Name.LocalName &
                        ":" & item.Elements().Single().Value).ToArray()
            End Using
        End Using
    End Function
End Module
