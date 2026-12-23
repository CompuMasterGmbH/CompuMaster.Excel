Imports System.Globalization
Imports System.IO
Imports System.Text
Imports DocumentFormat.OpenXml.Spreadsheet
Imports SkiaSharp

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Partial Class PdfWorksheet

            Private Sub DrawHeaderFooter(canvas As SKCanvas, index As Integer, sheetPage As Integer, total As Integer, scale As Double)
                Dim settings = _part.Worksheet.GetFirstChild(Of HeaderFooter)()
                Dim pageSetup = _part.Worksheet.GetFirstChild(Of PageSetup)()
                Dim pageNumber = If(If(pageSetup?.UseFirstPageNumber?.Value, False),
                    CInt(If(pageSetup?.FirstPageNumber?.Value, 1UI)) + sheetPage, index + 1)
                Dim margins = _layout.Margins
                Dim left = If(If(settings?.AlignWithMargins?.Value, True), margins.Left, 0)
                Dim right = _layout.PaperWidth - If(If(settings?.AlignWithMargins?.Value, True), margins.Right, 0)
                Dim textScale = If(If(settings?.ScaleWithDoc?.Value, True), scale, 1)
                Dim fields = _layout.HeaderFooterForPage(index)
                DrawHeaderFooterContent(canvas, fields.Header, fields.PictureSuffix, left, right, margins.Header, textScale, pageNumber, total, bottom:=False)
                DrawHeaderFooterContent(canvas, fields.Footer, fields.PictureSuffix, left, right, _layout.PaperHeight - margins.Footer, textScale, pageNumber, total, bottom:=True)
            End Sub

            Private Sub DrawHeaderFooterContent(canvas As SKCanvas, value As String, pictureSuffix As String, left As Double, right As Double,
                                                edge As Double, scale As Double, pageNumber As Integer, total As Integer, bottom As Boolean)
                If String.IsNullOrEmpty(value) Then Return
                Dim sections As List(Of PdfHeaderRun)() = {New List(Of PdfHeaderRun), New List(Of PdfHeaderRun), New List(Of PdfHeaderRun)}
                Dim section = 1
                Dim normal As New PdfCellStyle With {.Family = "Calibri"}
                ApplyPdfFont(normal, NormalPrintFont(_styles))
                Dim defaults As New PdfCellStyle With {.Family = normal.Family, .Size = normal.Size}
                Dim style = defaults.Copy()
                Dim copy As New StringBuilder()
                Dim flush As Action = Sub()
                                          If copy.Length = 0 Then Return
                                          sections(section).Add(New PdfHeaderRun(copy.ToString(), style.Copy()))
                                          copy.Clear()
                                      End Sub
                Dim index = 0
                While index < value.Length
                    Dim character = value(index)
                    index += 1
                    If character <> "&"c OrElse index = value.Length Then
                        copy.Append(character)
                        Continue While
                    End If
                    Dim code = value(index)
                    index += 1
                    If Char.IsDigit(code) Then
                        flush()
                        Dim first = index - 1
                        While index < value.Length AndAlso Char.IsDigit(value(index))
                            index += 1
                        End While
                        Dim size As Single
                        If Single.TryParse(value.Substring(first, index - first), NumberStyles.None, CultureInfo.InvariantCulture, size) Then
                            style.Size = Math.Max(1, Math.Min(size, 409))
                        End If
                        Continue While
                    End If
                    Select Case code
                        Case "&"c : copy.Append("&"c)
                        Case "L"c, "C"c, "R"c
                            flush()
                            section = If(code = "L"c, 0, If(code = "C"c, 1, 2))
                            style = defaults.Copy()
                        Case "P"c, "N"c
                            Dim number = If(code = "P"c, pageNumber, total)
                            If code = "P"c AndAlso index + 1 < value.Length AndAlso (value(index) = "+"c OrElse value(index) = "-"c) AndAlso Char.IsDigit(value(index + 1)) Then
                                Dim first = index
                                index += 1
                                While index < value.Length AndAlso Char.IsDigit(value(index))
                                    index += 1
                                End While
                                Dim delta As Integer
                                If Integer.TryParse(value.Substring(first, index - first), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, delta) Then
                                    number = CInt(Math.Max(Integer.MinValue, Math.Min(Integer.MaxValue, CLng(number) + delta)))
                                End If
                            End If
                            copy.Append(number.ToString(_settings.Culture))
                        Case "A"c : copy.Append(_name)
                        Case "F"c : copy.Append(Path.GetFileName(_owner.WorkbookFilePath))
                        Case "Z"c
                            Dim directory = Path.GetDirectoryName(_owner.WorkbookFilePath)
                            If Not String.IsNullOrEmpty(directory) Then
                                copy.Append(directory)
                                Dim last = directory(directory.Length - 1)
                                If last <> Path.DirectorySeparatorChar AndAlso last <> Path.AltDirectorySeparatorChar Then copy.Append(Path.DirectorySeparatorChar)
                            End If
                        Case "D"c : copy.Append(_settings.Timestamp.ToString("d", _settings.Culture))
                        Case "T"c : copy.Append(_settings.Timestamp.ToString("t", _settings.Culture))
                        Case "B"c, "I"c, "U"c, "E"c, "S"c
                            flush()
                            If code = "B"c Then style.Bold = Not style.Bold
                            If code = "I"c Then style.Italic = Not style.Italic
                            If code = "U"c OrElse code = "E"c Then style.Underline = Not style.Underline
                            If code = "S"c Then style.Strike = Not style.Strike
                        Case """"c
                            flush()
                            Dim finish = value.IndexOf(""""c, index)
                            If finish < 0 Then Exit While
                            Dim type = value.Substring(index, finish - index).Split(","c)
                            If type(0) <> "-" AndAlso type(0) <> "" Then style.Family = type(0)
                            If type.Length > 1 AndAlso type(1) <> "-" Then
                                style.Bold = type(1).IndexOf("Bold", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                                    type(1).IndexOf("Fett", StringComparison.OrdinalIgnoreCase) >= 0
                                style.Italic = type(1).IndexOf("Italic", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                                    type(1).IndexOf("Kursiv", StringComparison.OrdinalIgnoreCase) >= 0
                            End If
                            index = finish + 1
                        Case "K"c
                            flush()
                            Dim color As SKColor
                            If index + 6 <= value.Length AndAlso SKColor.TryParse("#" & value.Substring(index, 6), color) Then
                                style.Ink = color
                                index += 6
                            Else
                                _settings.Unsupported($"Sheet '{_name}' contains a header or footer theme color.")
                                index = Math.Min(value.Length, index + 5)
                            End If
                        Case "G"c
                            flush()
                            Dim picture = GetHeaderPicture("LCR"(section) & If(bottom, "F", "H") & pictureSuffix)
                            If picture IsNot Nothing Then sections(section).Add(New PdfHeaderRun(picture))
                        Case "X"c, "Y"c, "O"c, "H"c
                            _settings.Unsupported($"Sheet '{_name}' uses the unsupported header or footer code &{code}.")
                        Case Else
                            copy.Append("&"c).Append(code)
                    End Select
                End While
                flush()
                Using paint As New SKPaint With {.IsAntialias = True}
                    For position = 0 To sections.Length - 1
                        Dim lines As New List(Of List(Of PdfHeaderRun)) From {New List(Of PdfHeaderRun)}
                        For Each run In sections(position)
                            If run.Picture IsNot Nothing Then
                                lines(lines.Count - 1).Add(run)
                                Continue For
                            End If
                            Dim parts = run.Text.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Split(ChrW(10))
                            For part = 0 To parts.Length - 1
                                If part > 0 Then lines.Add(New List(Of PdfHeaderRun))
                                lines(lines.Count - 1).Add(New PdfHeaderRun(parts(part), run.Style))
                            Next
                        Next
                        Dim lineHeights = lines.Select(Function(line) CSng(line.Select(
                            Function(run) If(run.Picture Is Nothing, run.Style.Size * 1.2, run.Picture.Height)).DefaultIfEmpty(defaults.Size * 1.2).Max() * scale)).ToArray()
                        Dim y = CSng(If(bottom, edge - lineHeights.Sum(), edge))
                        For lineIndex = 0 To lines.Count - 1
                            Dim line = lines(lineIndex)
                            Dim width As Single = 0
                            For Each run In line
                                If run.Picture IsNot Nothing Then
                                    width += CSng(run.Picture.Width * scale)
                                    Continue For
                                End If
                                Using font = CreateFont(run.Style.Family, CSng(run.Style.Size * scale), run.Style.Bold, run.Style.Italic)
                                    width += font.MeasureText(run.Text)
                                End Using
                            Next
                            Dim x = CSng(If(position = 0, left, If(position = 1, (left + right - width) / 2, right - width)))
                            Dim baseline = y + lineHeights(lineIndex) * 0.8F
                            For Each run In line
                                Dim picture = run.Picture
                                If picture IsNot Nothing Then
                                    Dim imageX = x + picture.Left * scale
                                    Dim imageY = y + picture.Top * scale
                                    Dim bounds = SkRect(imageX, imageY, imageX + picture.Width * scale, imageY + picture.Height * scale)
                                    canvas.DrawImage(picture.Image, bounds, New SKSamplingOptions(SKFilterMode.Linear))
                                    x += CSng(picture.Width * scale)
                                    Continue For
                                End If
                                Using font = CreateFont(run.Style.Family, CSng(run.Style.Size * scale), run.Style.Bold, run.Style.Italic)
                                    paint.Color = run.Style.Ink
                                    canvas.DrawText(run.Text, x, baseline, SKTextAlign.Left, font, paint)
                                    Dim length = font.MeasureText(run.Text)
                                    paint.StrokeWidth = Math.Max(0.35F, font.Size / 16)
                                    If run.Style.Underline Then canvas.DrawLine(x, baseline + 1, x + length, baseline + 1, paint)
                                    If run.Style.Strike Then canvas.DrawLine(x, baseline - font.Size / 3, x + length, baseline - font.Size / 3, paint)
                                    x += length
                                End Using
                            Next
                            y += lineHeights(lineIndex)
                        Next
                    Next
                End Using
            End Sub

            Private Structure PdfHeaderRun
                Friend ReadOnly Text As String
                Friend ReadOnly Style As PdfCellStyle
                Friend ReadOnly Picture As PdfHeaderPicture

                Friend Sub New(text As String, style As PdfCellStyle)
                    Me.Text = text
                    Me.Style = style
                End Sub

                Friend Sub New(picture As PdfHeaderPicture)
                    Me.Picture = picture
                End Sub
            End Structure

        End Class

    End Class

End Namespace
