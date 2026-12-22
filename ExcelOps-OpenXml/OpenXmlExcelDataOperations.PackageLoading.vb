Imports System.IO
Imports System.IO.Compression
Imports System.Xml
Imports DocumentFormat.OpenXml.Packaging

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private ReadOnly Property PackageLoadLimits As OpenXmlPackageLoadLimits
            Get
                Return If(LoadOptions.OpenXmlPackageLoadLimits, OpenXmlPackageLoadLimits.Default)
            End Get
        End Property

        Private Function PackageOpenSettings() As OpenSettings
            Return New OpenSettings With {
                .AutoSave = False,
                .MaxCharactersInPart = PackageLoadLimits.MaxXmlPartCharacters
            }
        End Function

        Private Function PackageXmlReaderSettings() As XmlReaderSettings
            Return New XmlReaderSettings With {
                .DtdProcessing = DtdProcessing.Prohibit,
                .XmlResolver = Nothing,
                .MaxCharactersInDocument = PackageLoadLimits.MaxXmlPartCharacters
            }
        End Function

        Private Sub CopyBoundedPackageInput(input As Stream, snapshot As MemoryStream)
            Dim maxBytes = PackageLoadLimits.MaxInputBytes
            If input.CanSeek AndAlso input.Length - input.Position > maxBytes Then
                Throw New InvalidDataException("The Open XML package exceeds the compressed input size limit.")
            End If

            Dim buffer(32767) As Byte
            Do
                Dim remaining = maxBytes - snapshot.Length
                Dim request = CInt(Math.Min(buffer.Length, remaining))
                If request < buffer.Length Then request += 1
                Dim bytesRead = input.Read(buffer, 0, request)
                If bytesRead = 0 Then Exit Do
                If bytesRead > remaining Then
                    Throw New InvalidDataException("The Open XML package exceeds the compressed input size limit.")
                End If
                snapshot.Write(buffer, 0, bytesRead)
            Loop
        End Sub

        Private Sub ValidatePackageInput(snapshot As MemoryStream)
            ValidateImportPackage(snapshot, PackageLoadLimits, Threading.CancellationToken.None)
        End Sub

        ' Shared with the import adapters before any third-party ZIP reader sees the snapshot.
        Friend Shared Sub ValidateImportPackage(snapshot As MemoryStream, limits As OpenXmlPackageLoadLimits, cancellationToken As Threading.CancellationToken)
            cancellationToken.ThrowIfCancellationRequested()
            CheckDeclaredZipEntryCount(snapshot, limits.MaxZipEntries)
            snapshot.Position = 0
            Using archive As New ZipArchive(snapshot, ZipArchiveMode.Read, leaveOpen:=True)
                If archive.Entries.Count > limits.MaxZipEntries Then
                    Throw New InvalidDataException("The Open XML package exceeds the ZIP entry count limit.")
                End If

                Dim remainingTotal = limits.MaxTotalUncompressedBytes
                For Each entry In archive.Entries
                    cancellationToken.ThrowIfCancellationRequested()
                    If entry.Length > limits.MaxEntryBytes Then
                        Throw New InvalidDataException("An Open XML ZIP entry exceeds the uncompressed entry size limit.")
                    End If
                    If IsPackageXmlEntry(entry.FullName) AndAlso entry.Length > limits.MaxXmlPartBytes Then
                        Throw New InvalidDataException("An Open XML ZIP entry exceeds the XML part size limit.")
                    End If
                    If entry.Length > remainingTotal Then
                        Throw New InvalidDataException("The Open XML package exceeds the total uncompressed size limit.")
                    End If
                    If entry.Length > 0 AndAlso (entry.CompressedLength = 0 OrElse entry.Length / CDbl(entry.CompressedLength) > limits.MaxCompressionRatio) Then
                        Throw New InvalidDataException("An Open XML ZIP entry exceeds the compression ratio limit.")
                    End If
                    remainingTotal -= entry.Length
                Next

                Dim buffer(32767) As Byte
                For Each entry In archive.Entries
                    cancellationToken.ThrowIfCancellationRequested()
                    ' Validate the size while reading actual data. The declared limits then also bound the total.
                    Dim remainingEntry = entry.Length
                    Using content = entry.Open()
                        Do
                            cancellationToken.ThrowIfCancellationRequested()
                            Dim request = CInt(Math.Min(buffer.Length, remainingEntry))
                            If request < buffer.Length Then request += 1
                            Dim bytesRead = content.Read(buffer, 0, request)
                            If bytesRead = 0 Then Exit Do
                            If bytesRead > remainingEntry Then
                                Throw New InvalidDataException("An Open XML ZIP entry has an inconsistent uncompressed size.")
                            End If
                            remainingEntry -= bytesRead
                        Loop
                    End Using
                    If remainingEntry <> 0 Then
                        Throw New InvalidDataException("An Open XML ZIP entry has an inconsistent uncompressed size.")
                    End If
                Next
            End Using
        End Sub

        Private Shared Function IsPackageXmlEntry(name As String) As Boolean
            Return name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) OrElse
                name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) OrElse
                name.EndsWith(".vml", StringComparison.OrdinalIgnoreCase)
        End Function

        Private Shared Sub CheckDeclaredZipEntryCount(snapshot As MemoryStream, maxEntries As Integer)
            ' Check the ordinary ZIP footer before ZipArchive materializes the directory.
            ' ZipArchive handles ZIP64 and verifies the parsed entry count.
            Const footerLength As Integer = 22
            Dim data = snapshot.GetBuffer()
            Dim length = CInt(snapshot.Length)
            For offset = length - footerLength To Math.Max(0, length - footerLength - UShort.MaxValue) Step -1
                If data(offset) <> &H50 OrElse data(offset + 1) <> &H4B OrElse
                   data(offset + 2) <> &H5 OrElse data(offset + 3) <> &H6 Then Continue For
                Dim commentLength = CInt(data(offset + 20)) Or (CInt(data(offset + 21)) << 8)
                If commentLength <> length - offset - footerLength Then Continue For

                Dim entryCount = CInt(data(offset + 10)) Or (CInt(data(offset + 11)) << 8)
                If entryCount <> UShort.MaxValue AndAlso entryCount > maxEntries Then
                    Throw New InvalidDataException("The Open XML package exceeds the ZIP entry count limit.")
                End If
                Exit For
            Next
        End Sub

    End Class

End Namespace
