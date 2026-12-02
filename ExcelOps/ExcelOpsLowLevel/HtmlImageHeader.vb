Imports System.IO

Namespace ExcelOps

    Friend NotInheritable Class HtmlImageHeader
        Private Sub New()
        End Sub

        Friend Shared Function ExtensionForMediaType(mediaType As String, allowSvg As Boolean) As String
            Select Case mediaType
                Case "image/png" : Return "png"
                Case "image/jpeg" : Return "jpg"
                Case "image/gif" : Return "gif"
                Case "image/webp" : Return "webp"
                Case "image/svg+xml"
                    If allowSvg Then Return "svg"
            End Select
            Throw New NotSupportedException($"HTML export does not support image type '{mediaType}'.")
        End Function

        Friend Shared Function Dimensions(data As Byte(), extension As String) As (Width As Long, Height As Long)
            Select Case extension
                Case "png"
                    If data.Length >= 33 AndAlso Matches(data, 0, ChrW(137) & "PNG" & ChrW(13) & ChrW(10) & ChrW(26) & ChrW(10)) AndAlso
                        ReadBigEndian(data, 8, 4) = 13 AndAlso Matches(data, 12, "IHDR") Then
                        Return (ReadBigEndian(data, 16, 4), ReadBigEndian(data, 20, 4))
                    End If
                Case "jpg"
                    Return JpegDimensions(data)
                Case "gif"
                    If data.Length >= 13 AndAlso (Matches(data, 0, "GIF87a") OrElse Matches(data, 0, "GIF89a")) Then
                        Return (ReadLittleEndian(data, 6, 2), ReadLittleEndian(data, 8, 2))
                    End If
                Case "webp"
                    If data.Length >= 30 AndAlso Matches(data, 0, "RIFF") AndAlso Matches(data, 8, "WEBP") Then
                        If Matches(data, 12, "VP8X") Then
                            Return (1 + ReadLittleEndian(data, 24, 3), 1 + ReadLittleEndian(data, 27, 3))
                        End If
                        If Matches(data, 12, "VP8L") AndAlso data(20) = &H2F Then
                            Dim size = ReadLittleEndian(data, 21, 4)
                            Return (1 + (size And &H3FFF), 1 + ((size >> 14) And &H3FFF))
                        End If
                        If Matches(data, 12, "VP8 ") AndAlso data(23) = &H9D AndAlso data(24) = 1 AndAlso data(25) = &H2A Then
                            Return (ReadLittleEndian(data, 26, 2) And &H3FFF, ReadLittleEndian(data, 28, 2) And &H3FFF)
                        End If
                    End If
            End Select
            Throw New InvalidDataException($"The embedded data does not have a valid {extension} image header.")
        End Function

        Private Shared Function JpegDimensions(data As Byte()) As (Width As Long, Height As Long)
            If data.Length >= 4 AndAlso data(0) = &HFF AndAlso data(1) = &HD8 Then
                Dim offset = 2
                While offset + 3 < data.Length AndAlso data(offset) = &HFF
                    offset += 1
                    While offset < data.Length AndAlso data(offset) = &HFF
                        offset += 1
                    End While
                    If offset + 2 >= data.Length Then Exit While
                    Dim marker = data(offset)
                    offset += 1
                    If marker = &HDA OrElse marker = &HD9 Then Exit While
                    Dim size = CInt(ReadBigEndian(data, offset, 2))
                    If size < 2 OrElse size > data.Length - offset Then Exit While
                    If marker >= &HC0 AndAlso marker <= &HCF AndAlso marker <> &HC4 AndAlso marker <> &HC8 AndAlso marker <> &HCC AndAlso size >= 8 Then
                        Return (ReadBigEndian(data, offset + 5, 2), ReadBigEndian(data, offset + 3, 2))
                    End If
                    offset += size
                End While
            End If
            Throw New InvalidDataException("The embedded data does not have a valid JPEG frame header.")
        End Function

        Private Shared Function Matches(data As Byte(), offset As Integer, value As String) As Boolean
            For i = 0 To value.Length - 1
                If data(offset + i) <> AscW(value(i)) Then Return False
            Next
            Return True
        End Function

        Private Shared Function ReadBigEndian(data As Byte(), offset As Integer, count As Integer) As Long
            Dim value = 0L
            For i = offset To offset + count - 1
                value = (value << 8) Or data(i)
            Next
            Return value
        End Function

        Private Shared Function ReadLittleEndian(data As Byte(), offset As Integer, count As Integer) As Long
            Dim value = 0L
            For i = offset + count - 1 To offset Step -1
                value = (value << 8) Or data(i)
            Next
            Return value
        End Function
    End Class

End Namespace
