Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Epplus4
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports NUnit.Framework
Imports OpenMcdf

Partial Public Class OpenXmlExcelOpsTest

    Private Const ExamplePassword As String = "Only-a-test-password"
    Private Const SecondPassword As String = "Rotated-test-password"

    <TestCase(".xlsx")>
    <TestCase(".xlsm")>
    <TestCase(".xltx")>
    <TestCase(".xltm")>
    Public Sub OpensAgileEncryptionFromAPathBytesAndStream(extension As String)
        Dim path = IO.Path.Combine(_directory, "Encrypted" & extension)
        SaveEncryptedFixture(path)

        Using root = RootStorage.OpenRead(path)
            Using package = root.OpenStream("EncryptedPackage")
                Assert.That(package.Length, [Is].GreaterThan(4096))
            End Using
            Using info = root.OpenStream("EncryptionInfo"), reader As New BinaryReader(info)
                Assert.That(reader.ReadUInt16(), [Is].EqualTo(4US))
                Assert.That(reader.ReadUInt16(), [Is].EqualTo(4US))
            End Using
        End Using

        Dim data = File.ReadAllBytes(path)
        Using byPath As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, EncryptionOptions(ExamplePassword)),
              byBytes As New OpenXmlExcelDataOperations(data, EncryptionOptions(ExamplePassword)),
              stream As New MemoryStream(data, writable:=False),
              byStream As New OpenXmlExcelDataOperations(stream, EncryptionOptions(ExamplePassword))
            For Each workbook In {byPath, byBytes, byStream}
                Assert.That(workbook.FileEncryptionEnabled, [Is].True)
                Assert.That(workbook.LookupCellValue(Of Double)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42))
                Assert.That(workbook.LookupCellValue(Of Double)("Sheet1", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(44))
                Assert.That(workbook.LookupCellValue(Of String)("Sheet1", 2, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(FixtureText()))
            Next
            Assert.That(stream.CanRead, [Is].True)
        End Using
    End Sub

    <TestCase(OpenXmlFileEncryptionMethod.StandardAes128, EncryptionAlgorithm.AES128)>
    <TestCase(OpenXmlFileEncryptionMethod.StandardAes192, EncryptionAlgorithm.AES192)>
    <TestCase(OpenXmlFileEncryptionMethod.StandardAes256, EncryptionAlgorithm.AES256)>
    Public Sub StandardEncryptionInteroperatesWithEpplus(method As OpenXmlFileEncryptionMethod, algorithm As EncryptionAlgorithm)
        Dim source = IO.Path.Combine(_directory, "EpplusStandard.xlsx")
        Dim copy = IO.Path.Combine(_directory, "OpenXmlStandard.xlsx")
        Dim resaved = IO.Path.Combine(_directory, "OpenXmlSaveAs.xlsx")
        Dim preserved = IO.Path.Combine(_directory, "Preserved.xlsx")
        Using package As New ExcelPackage()
            Dim sheet = package.Workbook.Worksheets.Add("Sheet1")
            sheet.Cells("A1").Value = FixtureText()
            sheet.Cells("B1").Value = 27
            package.Encryption.Version = EncryptionVersion.Standard
            package.Encryption.Algorithm = algorithm
            package.Encryption.Password = ExamplePassword
            package.SaveAs(New FileInfo(source))
        End Using

        AssertInvalidEncryptionPassword(source, SecondPassword)
        Dim limits = New OpenXmlPackageLoadLimits(maxPasswordHashIterations:=49999)
        Dim failure = Assert.Throws(Of FileCorruptedOrInvalidFileFormatException)(
            Sub()
                Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, EncryptionOptions(ExamplePassword, limits))
                End Using
            End Sub)
        Assert.That(failure.InnerException.Message, Does.Contain("iteration count"))

        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, EncryptionOptions(ExamplePassword))
            Assert.That(workbook.LookupCellValue(Of String)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(FixtureText()))
            workbook.WriteCellFormula("Sheet1", 0, 2, "B1*2", False)
            workbook.SaveCopyAs(preserved, recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset)
            workbook.SaveCopyAs(copy, recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset, SecondPassword, method)
            workbook.SetFileEncryptionPassword(SecondPassword, method)
            workbook.SaveAs(resaved, recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        For Each path In {copy, resaved, preserved}
            Dim chosenPassword = If(path = preserved, ExamplePassword, SecondPassword)
            Using root = RootStorage.OpenRead(path), info = root.OpenStream("EncryptionInfo"), reader As New BinaryReader(info)
                Assert.That(reader.ReadUInt16(), [Is].EqualTo(4US))
                Assert.That(reader.ReadUInt16(), [Is].EqualTo(2US))
                info.Position = 28
                Assert.That(reader.ReadUInt32(), [Is].EqualTo(CUInt(method)))
            End Using
            Using package As New ExcelPackage(New FileInfo(path), chosenPassword)
                Dim sheet = package.Workbook.Worksheets("Sheet1")
                Assert.That(sheet.Cells("A1").GetValue(Of String)(), [Is].EqualTo(FixtureText()))
                Assert.That(sheet.Cells("C1").GetValue(Of Integer)(), [Is].EqualTo(54))
            End Using
            Using workbook As New OpenXmlExcelDataOperations(File.ReadAllBytes(path), EncryptionOptions(chosenPassword))
                Assert.That(workbook.LookupCellValue(Of Double)("Sheet1", 0, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(54))
            End Using
        Next
    End Sub

    <Test>
    Public Sub OrdinarySavesPreserveEncryptionAndExplicitCopiesHaveTheirOwnPassword()
        Dim source = IO.Path.Combine(_directory, "Original.xlsx")
        Dim kept = IO.Path.Combine(_directory, "Kept.xlsx")
        Dim changed = IO.Path.Combine(_directory, "Changed.xlsx")
        Dim plaintext = IO.Path.Combine(_directory, "Plain.xlsx")
        SaveEncryptedFixture(source)
        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, EncryptionOptions(ExamplePassword))
            workbook.WriteCellValue("Sheet1", 0, 0, 50)
            workbook.Save(recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset)
            workbook.SaveCopyAs(kept, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
            workbook.SaveCopyAs(changed, recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset, SecondPassword)
            Assert.Throws(Of ArgumentException)(
                Sub() workbook.SaveCopyAs(source, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset, fileEncryptionPassword:=Nothing))
            workbook.SaveCopyAs(plaintext, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset, fileEncryptionPassword:=Nothing)
            Assert.That(workbook.FilePath, [Is].EqualTo(source))
            Assert.That(workbook.FileEncryptionEnabled, [Is].True)
        End Using

        For Each path In {source, kept, changed, plaintext}
            Dim password = If(path = changed, SecondPassword, If(path = plaintext, Nothing, ExamplePassword))
            Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, EncryptionOptions(password))
                Assert.That(workbook.FileEncryptionEnabled, [Is].EqualTo(password IsNot Nothing))
                Assert.That(workbook.LookupCellValue(Of Double)("Sheet1", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(52))
            End Using
        Next
    End Sub

    <Test>
    Public Sub PasswordChangesAndRemovalApplyToSubsequentSaves()
        Dim original = IO.Path.Combine(_directory, "Original.xlsx")
        Dim changed = IO.Path.Combine(_directory, "Changed.xlsx")
        SaveEncryptedFixture(original)
        Using workbook As New OpenXmlExcelDataOperations(original, OpenMode.OpenExistingFile, EncryptionOptions(ExamplePassword))
            workbook.SetFileEncryptionPassword(SecondPassword)
            workbook.SaveAs(changed, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        AssertInvalidEncryptionPassword(changed, ExamplePassword)
        Using workbook As New OpenXmlExcelDataOperations(changed, OpenMode.OpenExistingFile, EncryptionOptions(SecondPassword))
            workbook.RemoveFileEncryption()
            workbook.Save(recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using workbook As New OpenXmlExcelDataOperations(changed, OpenMode.OpenExistingFile, EncryptionOptions(Nothing))
            Assert.That(workbook.FileEncryptionEnabled, [Is].False)
        End Using
    End Sub

    <Test>
    Public Sub RejectsMissingAndIncorrectPasswordsAndEnforcesEncryptionWorkLimits()
        Dim path = IO.Path.Combine(_directory, "Encrypted.xlsx")
        SaveEncryptedFixture(path)
        AssertInvalidEncryptionPassword(path, Nothing)
        AssertInvalidEncryptionPassword(path, SecondPassword)

        Dim limits = New OpenXmlPackageLoadLimits(maxPasswordHashIterations:=99999)
        Dim failure = Assert.Throws(Of FileCorruptedOrInvalidFileFormatException)(
            Sub()
                Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, EncryptionOptions(ExamplePassword, limits))
                End Using
            End Sub)
        Assert.That(failure.InnerException.Message, Does.Contain("iteration count"))
    End Sub

    <Test>
    Public Sub KeepsPlaintextWorkbooksUnencryptedWithAnUnusedOpeningPassword()
        Dim path = IO.Path.Combine(_directory, "Plain.xlsx")
        Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.CreateFile, EncryptionOptions(Nothing))
            workbook.Save()
        End Using
        Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, EncryptionOptions(ExamplePassword))
            Assert.That(workbook.FileEncryptionEnabled, [Is].False)
        End Using
    End Sub

    <Test>
    Public Sub RejectsAnEncryptedPackageThatFailsItsIntegrityCheck()
        Dim path = IO.Path.Combine(_directory, "Encrypted.xlsx")
        SaveEncryptedFixture(path)
        Using root = RootStorage.Open(path, FileMode.Open, FileAccess.ReadWrite)
            Using package = root.OpenStream("EncryptedPackage")
                package.Position = package.Length - 1
                Dim lastByte = package.ReadByte()
                package.Position -= 1
                package.WriteByte(CByte(lastByte Xor 1))
            End Using
        End Using
        Dim failure = Assert.Throws(Of FileCorruptedOrInvalidFileFormatException)(
            Sub()
                Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, EncryptionOptions(ExamplePassword))
                End Using
            End Sub)
        Assert.That(failure.InnerException.Message, Does.Contain("integrity check"))
    End Sub

    Private Shared Sub AssertInvalidEncryptionPassword(path As String, password As String)
        Assert.Throws(Of FilePasswordProtectedMismatchException)(
            Sub()
                Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, EncryptionOptions(password))
                End Using
            End Sub)
    End Sub

    Private Shared Sub SaveEncryptedFixture(path As String)
        Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.CreateFile, EncryptionOptions(Nothing))
            workbook.WriteCellValue("Sheet1", 0, 0, 42)
            workbook.WriteCellValue("Sheet1", 2, 0, FixtureText())
            workbook.WriteCellFormula("Sheet1", 0, 1, "A1+2", False)
            workbook.SetFileEncryptionPassword(ExamplePassword)
            workbook.Save(recalculateWorkbook:=True, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
    End Sub

    Private Shared Function FixtureText() As String
        Dim bytes(11999) As Byte
        Dim generator As New Random(941)
        generator.NextBytes(bytes)
        Return Convert.ToBase64String(bytes)
    End Function

    Private Shared Function EncryptionOptions(password As String, Optional limits As OpenXmlPackageLoadLimits = Nothing) As ExcelDataOperationsOptions
        Return New ExcelDataOperationsOptions(WriteProtectionMode.ReadWrite) With {
            .PasswordForOpening = password,
            .DisableCalculationEngine = False,
            .OpenXmlPackageLoadLimits = limits
        }
    End Function

End Class
