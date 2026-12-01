Imports System.IO
Imports System.Xml
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework

<TestFixture>
Public Class OpenXmlPackageLoadLimitsTest

    ' Exercise the resource budgets with a regular workbook and small custom limits.
    <TestCase("ZIP entry count")>
    <TestCase("uncompressed entry size")>
    <TestCase("total uncompressed size")>
    <TestCase("XML part size")>
    <TestCase("compression ratio")>
    Public Sub RejectsPackagesAboveConfiguredArchiveLimits(limit As String)
        Dim limits As OpenXmlPackageLoadLimits
        Select Case limit
            Case "ZIP entry count"
                limits = New OpenXmlPackageLoadLimits(maxZipEntries:=1)
            Case "uncompressed entry size"
                limits = New OpenXmlPackageLoadLimits(maxEntryBytes:=32)
            Case "total uncompressed size"
                limits = New OpenXmlPackageLoadLimits(maxTotalUncompressedBytes:=32)
            Case "XML part size"
                limits = New OpenXmlPackageLoadLimits(maxXmlPartBytes:=32)
            Case "compression ratio"
                limits = New OpenXmlPackageLoadLimits(maxCompressionRatio:=1)
            Case Else
                Throw New ArgumentOutOfRangeException(NameOf(limit))
        End Select

        Dim failure = Assert.Throws(Of FileCorruptedOrInvalidFileFormatException)(
            Sub()
                Using workbook As New OpenXmlExcelDataOperations(File.ReadAllBytes(ReferencePath()), Options(limits))
                End Using
            End Sub)
        Assert.That(failure.InnerException, [Is].TypeOf(Of InvalidDataException)())
        Assert.That(failure.InnerException.Message, Does.Contain(limit))
    End Sub

    <Test>
    Public Sub EnforcesTheSameCompressedSizeLimitForPathsAndByteArrays()
        Dim path = ReferencePath()
        Dim data = File.ReadAllBytes(path)
        Dim optionsWithSmallLimit = Options(New OpenXmlPackageLoadLimits(maxInputBytes:=data.LongLength - 1))
        Dim pathFailure = Assert.Throws(Of FileCorruptedOrInvalidFileFormatException)(
            Sub()
                Using workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, optionsWithSmallLimit)
                End Using
            End Sub)
        Dim bytesFailure = Assert.Throws(Of FileCorruptedOrInvalidFileFormatException)(
            Sub()
                Using workbook As New OpenXmlExcelDataOperations(data, optionsWithSmallLimit)
                End Using
            End Sub)
        Assert.That(pathFailure.InnerException.Message, Does.Contain("compressed input size"))
        Assert.That(bytesFailure.InnerException.Message, Does.Contain("compressed input size"))
    End Sub

    <Test>
    Public Sub StopsReadingNonSeekableInputAtTheLimitAndLeavesTheStreamOpen()
        Dim data = File.ReadAllBytes(ReferencePath())
        Const maxBytes As Integer = 128
        Using input As New NonSeekableInput(data)
            Dim failure = Assert.Throws(Of FileCorruptedOrInvalidFileFormatException)(
                Sub()
                    Using workbook As New OpenXmlExcelDataOperations(input, Options(New OpenXmlPackageLoadLimits(maxInputBytes:=maxBytes)))
                    End Using
                End Sub)
            Assert.That(failure.InnerException.Message, Does.Contain("compressed input size"))
            Assert.That(input.BytesRead, [Is].EqualTo(maxBytes + 1))
            Assert.That(input.CanRead, [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub AcceptsInputExactlyAtTheCompressedSizeLimit()
        Dim data = File.ReadAllBytes(ReferencePath())
        Using input As New NonSeekableInput(data)
            Using workbook As New OpenXmlExcelDataOperations(input, Options(New OpenXmlPackageLoadLimits(maxInputBytes:=data.LongLength)))
                Assert.That(workbook.IsClosed, [Is].False)
            End Using
            Assert.That(input.CanRead, [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub AppliesTheCharacterLimitToSdkXmlParsing()
        Dim failure = Assert.Throws(Of FileCorruptedOrInvalidFileFormatException)(
            Sub()
                Using workbook As New OpenXmlExcelDataOperations(File.ReadAllBytes(ReferencePath()),
                    Options(New OpenXmlPackageLoadLimits(maxXmlPartCharacters:=32)))
                End Using
            End Sub)
        Assert.That(failure.InnerException, [Is].TypeOf(Of XmlException)())
    End Sub

    Private Shared Function ReferencePath() As String
        Return TestEnvironment.FullPathOfExistingTestFile("test_data", "ExcelOpsGrund01.xlsx")
    End Function

    Private Shared Function Options(limits As OpenXmlPackageLoadLimits) As ExcelDataOperationsOptions
        Return New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
            .OpenXmlPackageLoadLimits = limits
        }
    End Function

    Private NotInheritable Class NonSeekableInput
        Inherits MemoryStream

        Friend Sub New(data As Byte())
            MyBase.New(data, writable:=False)
        End Sub

        Public Overrides ReadOnly Property CanSeek As Boolean
            Get
                Return False
            End Get
        End Property

        Public Property BytesRead As Integer

        Public Overrides Function Read(buffer As Byte(), offset As Integer, count As Integer) As Integer
            Dim readCount = MyBase.Read(buffer, offset, count)
            BytesRead += readCount
            Return readCount
        End Function
    End Class

End Class
