Imports System.IO
Imports System.Security.Cryptography
Imports System.Security.Cryptography.X509Certificates
Imports System.Text
Imports System.Xml.Linq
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

    ' The packages use Windows CNG for symmetric encryption and an independent MS-OFFCRYPTO envelope.
    <TestCase("AesCfb-DesX")>
    <TestCase("Rc2-TripleDes")>
    <TestCase("Des-TripleDes112")>
    Public Sub OpensWindowsCngLegacyAgileFixtures(fixtureName As String)
        Const password As String = "Legacy-Fixture-Only"
        Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", "LegacyAgile-" & fixtureName & ".xlsx")
        Dim copy = IO.Path.Combine(_directory, "Rekeyed.xlsx")
        AssertInvalidEncryptionPassword(source, SecondPassword)
        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, EncryptionOptions(password))
            Assert.That(workbook.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(417))
            workbook.SaveCopyAs(copy, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using workbook As New OpenXmlExcelDataOperations(copy, OpenMode.OpenExistingFile, EncryptionOptions(password))
            Assert.That(workbook.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(417))
        End Using
    End Sub

    <Test>
    Public Sub CertificateEncryptionOpensAndResavesWithTheSameRecipient()
        Dim path = IO.Path.Combine(_directory, "Certificate.xlsx")
        Dim copy = IO.Path.Combine(_directory, "CertificateCopy.xlsx")
#If NETFRAMEWORK Then
        Using rsa As RSA = New RSACng(2048)
#Else
        Using rsa As RSA = System.Security.Cryptography.RSA.Create(2048)
#End If
            Dim request As New CertificateRequest("CN=ExcelOps test", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1)
            Using certificate = request.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(1)),
                  publicOnly As New X509Certificate2(certificate.RawData)
                Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.CreateFile, EncryptionOptions(Nothing))
                    workbook.WriteCellValue("Sheet1", 0, 0, 25)
                    workbook.SetFileEncryptionCertificate(publicOnly)
                    workbook.Save()
                End Using
                Dim options = EncryptionOptions(Nothing)
                options.OpenXmlCertificateForOpening = publicOnly
                Assert.Throws(Of FilePasswordProtectedMismatchException)(
                    Sub()
                        Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, options)
                        End Using
                    End Sub)
                options.OpenXmlCertificateForOpening = certificate
                Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, options)
                    Assert.That(workbook.FileEncryptionEnabled, [Is].True)
                    Assert.That(workbook.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(25))
                    workbook.WriteCellValue("Sheet1", 0, 0, 60)
                    workbook.SaveCopyAs(copy, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                Using workbook As New OpenXmlExcelDataOperations(copy, OpenMode.OpenExistingFile, options)
                    Assert.That(workbook.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(60))
                End Using
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ExtensibleEncryptionUsesOnlyTheRegisteredProviderAndPreservesItOnSave()
        Dim path = IO.Path.Combine(_directory, "Provider.xlsx")
        Dim copy = IO.Path.Combine(_directory, "ProviderCopy.xlsx")
        Dim provider As New FixtureEncryptionProvider(Guid.NewGuid())
        Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.CreateFile, EncryptionOptions(Nothing))
            workbook.WriteCellValue("Sheet1", 0, 0, 81)
            workbook.SetFileEncryptionProvider(provider)
            workbook.Save()
        End Using
        Dim options = EncryptionOptions(Nothing)
        Dim mismatched As New FixtureEncryptionProvider(Guid.NewGuid())
        options.OpenXmlExtensibleEncryptionProvider = mismatched
        Assert.Throws(Of NotSupportedException)(
            Sub()
                Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, options)
                End Using
            End Sub)
        Assert.That(mismatched.Opened, [Is].False)
        options.OpenXmlExtensibleEncryptionProvider = provider
        Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, options)
            Assert.That(workbook.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(81))
            workbook.WriteCellValue("Sheet1", 0, 0, 94)
            workbook.SaveCopyAs(copy, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using workbook As New OpenXmlExcelDataOperations(copy, OpenMode.OpenExistingFile, options)
            Assert.That(workbook.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(94))
        End Using
    End Sub

    Private NotInheritable Class FixtureEncryptionProvider
        Implements IOpenXmlExtensibleEncryptionProvider

        Private ReadOnly _key As Byte() = Enumerable.Range(1, 32).Select(Function(index) CByte(index)).ToArray()

        Friend Sub New(id As Guid)
            ProviderId = id
        End Sub

        Public ReadOnly Property ProviderId As Guid Implements IOpenXmlExtensibleEncryptionProvider.ProviderId

        Friend Property Opened As Boolean

        Public Function Decrypt(container As Stream, maximumPlaintextBytes As Long) As Stream Implements IOpenXmlExtensibleEncryptionProvider.Decrypt
            Opened = True
            Using root = RootStorage.Open(container, StorageModeFlags.LeaveOpen), package = root.OpenStream("EncryptedPackage"),
                  reader As New BinaryReader(package), aes = System.Security.Cryptography.Aes.Create(), tagger As New HMACSHA256(_key)
                Dim length = reader.ReadInt64()
                If length <= 0 OrElse length > maximumPlaintextBytes Then Throw New InvalidDataException("Invalid test package size.")
                Dim tag = reader.ReadBytes(32)
                Dim authenticated = reader.ReadBytes(CInt(package.Length - package.Position))
                If Not tag.SequenceEqual(tagger.ComputeHash(authenticated)) Then Throw New InvalidDataException("Invalid test package authentication.")
                aes.Key = _key
                aes.IV = authenticated.Take(16).ToArray()
                Using cipher = aes.CreateDecryptor()
                    Dim decoded = cipher.TransformFinalBlock(authenticated, 16, authenticated.Length - 16)
                    If decoded.Length <> length Then Throw New InvalidDataException("Incorrect test package length.")
                    Return New MemoryStream(decoded, writable:=False)
                End Using
            End Using
        End Function

        Public Sub Encrypt(plaintext As Stream, container As Stream) Implements IOpenXmlExtensibleEncryptionProvider.Encrypt
            Using copy As New MemoryStream(), aes = System.Security.Cryptography.Aes.Create(), tagger As New HMACSHA256(_key),
                  root = RootStorage.Create(container, OpenMcdf.Version.V3, StorageModeFlags.LeaveOpen)
                plaintext.CopyTo(copy)
                aes.Key = _key
                Dim authenticated As Byte()
                Using cipher = aes.CreateEncryptor()
                    authenticated = aes.IV.Concat(cipher.TransformFinalBlock(copy.GetBuffer(), 0, CInt(copy.Length))).ToArray()
                End Using
                Using package = root.CreateStream("EncryptedPackage"), writer As New BinaryWriter(package)
                    writer.Write(copy.Length)
                    writer.Write(tagger.ComputeHash(authenticated))
                    writer.Write(authenticated)
                End Using
                Using info = root.CreateStream("EncryptionInfo"), writer As New BinaryWriter(info)
                    Dim providerName = Encoding.Unicode.GetBytes(ProviderId.ToString("B") & ChrW(0))
                    writer.Write(4US)
                    writer.Write(3US)
                    writer.Write(&H10UI)
                    writer.Write(CUInt(32 + providerName.Length))
                    writer.Write(&H10UI)
                    writer.Write(New Byte(27) {})
                    writer.Write(providerName)
                    Dim ns As XNamespace = "urn:schemas-microsoft-com:office:office"
                    Dim metadata = New XElement(ns + "EncryptionData", New XElement(ns + "EncryptionProvider",
                        New XAttribute("Id", ProviderId.ToString("B")), New XAttribute("Url", "https://example.invalid"),
                        New XElement(ns + "EncryptionProviderData")))
                    writer.Write(Encoding.Unicode.GetPreamble())
                    writer.Write(Encoding.Unicode.GetBytes(metadata.ToString()))
                End Using
            End Using
        End Sub

    End Class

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
            workbook.ReloadFromFile()
            Assert.That(workbook.PasswordForOpening, [Is].EqualTo(ExamplePassword))
            workbook.SetFileEncryptionPassword(SecondPassword)
            workbook.SaveAs(changed, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
            workbook.ReloadFromFile()
            Assert.That(workbook.FileEncryptionEnabled, [Is].True)
            Assert.That(workbook.PasswordForOpening, [Is].EqualTo(SecondPassword))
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
