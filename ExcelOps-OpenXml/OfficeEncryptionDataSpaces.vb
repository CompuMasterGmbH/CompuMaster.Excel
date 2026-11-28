Imports System.IO
Imports System.Text
Imports OpenMcdf

Namespace ExcelOps

    ' Writes the ECMA-376 data space records described by MS-OFFCRYPTO 2.1 and 2.3.4.
    Friend NotInheritable Class OfficeEncryptionDataSpaces

        Private Const DataSpaceName As String = "StrongEncryptionDataSpace"
        Private Const TransformName As String = "StrongEncryptionTransform"
        Private Const TransformId As String = "{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}"

        Private Sub New()
        End Sub

        Friend Shared Sub Write(root As RootStorage)
            Dim space = root.CreateStorage(ChrW(6) & "DataSpaces")
            Using entry As New BinaryWriter(space.CreateStream("Version"))
                WriteUnicode(entry, "Microsoft.Container.DataSpaces")
                WriteVersions(entry)
            End Using

            Const packageStream As String = "EncryptedPackage"
            Using entry As New BinaryWriter(space.CreateStream("DataSpaceMap"))
                entry.Write(8)
                entry.Write(1)
                entry.Write(12 + UnicodeRecordSize(packageStream) + UnicodeRecordSize(DataSpaceName))
                entry.Write(1)
                entry.Write(0)
                WriteUnicode(entry, packageStream)
                WriteUnicode(entry, DataSpaceName)
            End Using

            Dim definition = space.CreateStorage("DataSpaceInfo")
            Using entry As New BinaryWriter(definition.CreateStream(DataSpaceName))
                entry.Write(8)
                entry.Write(1)
                WriteUnicode(entry, TransformName)
            End Using

            Dim transform = space.CreateStorage("TransformInfo").CreateStorage(TransformName)
            Using entry As New BinaryWriter(transform.CreateStream(ChrW(6) & "Primary"))
                entry.Write(8 + UnicodeRecordSize(TransformId))
                entry.Write(1)
                WriteUnicode(entry, TransformId)
                WriteUnicode(entry, "Microsoft.Container.EncryptionTransform")
                WriteVersions(entry)
                ' The Agile record leaves legacy algorithm fields empty.
                entry.Write(0)
                entry.Write(0)
                entry.Write(4)
            End Using
        End Sub

        Private Shared Sub WriteVersions(writer As BinaryWriter)
            For index = 1 To 3
                writer.Write(CUShort(1))
                writer.Write(CUShort(0))
            Next
        End Sub

        Private Shared Function UnicodeRecordSize(value As String) As Integer
            Return 4 + value.Length * 2 + (value.Length Mod 2) * 2
        End Function

        Private Shared Sub WriteUnicode(writer As BinaryWriter, value As String)
            Dim bytes = Encoding.Unicode.GetBytes(value)
            writer.Write(bytes.Length)
            writer.Write(bytes)
            If bytes.Length Mod 4 <> 0 Then writer.Write(CUShort(0))
        End Sub

    End Class

End Namespace
