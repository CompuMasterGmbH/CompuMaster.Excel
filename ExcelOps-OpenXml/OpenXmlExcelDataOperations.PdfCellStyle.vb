Imports System.Globalization
Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml.Spreadsheet
Imports SkiaSharp

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Class PdfCellStyle
            Friend Family As String
            Friend Size As Single = 11
            Friend Bold As Boolean
            Friend Italic As Boolean
            Friend Underline As Boolean
            Friend Strike As Boolean
            Friend Ink As SKColor = SKColors.Black
            Friend Fill As SKColor?
            Friend Border As Border
            Friend Horizontal As HorizontalAlignmentValues = HorizontalAlignmentValues.General
            Friend Vertical As VerticalAlignmentValues = VerticalAlignmentValues.Bottom
            Friend Wrap As Boolean
            Friend Shrink As Boolean
            Friend Indent As Single
            Friend Rotation As Integer

            Friend Function Copy() As PdfCellStyle
                Return DirectCast(MemberwiseClone(), PdfCellStyle)
            End Function
        End Class

        Private NotInheritable Partial Class PdfWorksheet

            Private Function CellStyle(index As UInteger) As PdfCellStyle
                Dim style As PdfCellStyle = Nothing
                If _styleCache.TryGetValue(index, style) Then Return style
                Dim format = GetCellFormat(_styles, index)
                Dim alignment = format?.Alignment
                Dim font = _styles?.Fonts?.Elements(Of Font)().ElementAtOrDefault(CInt(If(format?.FontId?.Value, 0UI)))
                Dim fill = _styles?.Fills?.Elements(Of Fill)().ElementAtOrDefault(CInt(If(format?.FillId?.Value, 0UI)))
                style = New PdfCellStyle With {
                    .Family = "Calibri",
                    .Border = _styles?.Borders?.Elements(Of Border)().ElementAtOrDefault(CInt(If(format?.BorderId?.Value, 0UI))),
                    .Horizontal = If(alignment?.Horizontal?.Value, HorizontalAlignmentValues.General),
                    .Vertical = If(alignment?.Vertical?.Value, VerticalAlignmentValues.Bottom),
                    .Wrap = If(alignment?.WrapText?.Value, False),
                    .Shrink = If(alignment?.ShrinkToFit?.Value, False),
                    .Indent = CSng(If(alignment?.Indent?.Value, 0UI)) * 3,
                    .Rotation = CInt(If(alignment?.TextRotation?.Value, 0UI))
                }
                ApplyPdfFont(style, font)
                style.Fill = PdfFill(fill)
                _styleCache.Add(index, style)
                Return style
            End Function

            Private Function ApplyPdfPivotStyle(base As PdfCellStyle, row As Integer, column As Integer) As PdfCellStyle
                Dim style = base
                For Each format In PivotCellStyles(_pivotStyles, row, column)
                    If style Is base Then style = base.Copy()
                    ApplyPdfFont(style, format.Font)
                    Dim fill = format.Fill?.PatternFill
                    If fill IsNot Nothing Then style.Fill = If(PdfColor(fill.BackgroundColor), If(PdfColor(fill.ForegroundColor), style.Fill))
                    If format.Border Is Nothing Then Continue For
                    Dim border = If(DirectCast(style.Border?.CloneNode(True), Border), New Border())
                    For Each edge In format.Border.ChildElements
                        Dim previous = border.ChildElements.FirstOrDefault(Function(item) item.LocalName = edge.LocalName)
                        previous?.Remove()
                        border.AddChild(edge.CloneNode(True))
                    Next
                    style.Border = border
                Next
                Return style
            End Function

            Private Sub ApplyPdfFont(style As PdfCellStyle, font As Font)
                If font Is Nothing Then Return
                Dim theme = _owner.WorkbookPart.ThemePart?.Theme?.ThemeElements?.FontScheme
                Dim scheme = font.FontScheme?.Val?.Value
                Dim themeFont As String = Nothing
                If scheme = FontSchemeValues.Major Then themeFont = theme?.MajorFont?.LatinFont?.Typeface?.Value
                If scheme = FontSchemeValues.Minor Then themeFont = theme?.MinorFont?.LatinFont?.Typeface?.Value
                style.Family = If(themeFont, If(font.FontName?.Val?.Value, style.Family))
                If font.FontSize?.Val IsNot Nothing Then style.Size = CSng(Math.Max(1, Math.Min(409, font.FontSize.Val.Value)))
                If font.Bold IsNot Nothing Then style.Bold = If(font.Bold.Val?.Value, True)
                If font.Italic IsNot Nothing Then style.Italic = If(font.Italic.Val?.Value, True)
                If font.Strike IsNot Nothing Then style.Strike = If(font.Strike.Val?.Value, True)
                If font.Underline IsNot Nothing Then style.Underline = If(font.Underline.Val?.Value, UnderlineValues.Single) <> UnderlineValues.None
                style.Ink = If(PdfColor(font.Color), style.Ink)
            End Sub

            Private Function PdfColor(color As ColorType) As SKColor?
                If color?.Indexed IsNot Nothing AndAlso color.Indexed.Value < CUInt(_indexedColors.Length) Then
                    Dim rgb = _indexedColors(CInt(color.Indexed.Value))
                    If rgb IsNot Nothing AndAlso (rgb.Length = 6 OrElse rgb.Length = 8) Then
                        Return SKColor.Parse(ApplyTint("#" & rgb.Substring(rgb.Length - 6), If(color.Tint?.Value, 0.0)))
                    End If
                End If
                Dim css = ResolveColor(color, _palette)
                If css Is Nothing AndAlso color?.Indexed?.Value = 0UI Then Return SKColors.Black
                If css Is Nothing Then Return Nothing
                Return SKColor.Parse(css)
            End Function

            Private Function PdfFill(fill As Fill) As SKColor?
                If fill Is Nothing Then Return Nothing
                Dim pattern = fill.PatternFill
                Dim kind = If(pattern?.PatternType?.Value, PatternValues.None)
                If fill.GradientFill IsNot Nothing OrElse (kind <> PatternValues.None AndAlso kind <> PatternValues.Solid) Then
                    _settings.Unsupported($"Sheet '{_name}' contains a gradient or patterned cell fill.")
                End If
                If kind = PatternValues.None Then Return Nothing
                Return If(PdfColor(pattern.ForegroundColor), PdfColor(pattern.BackgroundColor))
            End Function

            Private Function CreateFont(family As String, size As Single, bold As Boolean, italic As Boolean) As SKFont
                Dim key = (family, bold, italic)
                Dim face As SKTypeface = Nothing
                If Not _typefaces.TryGetValue(key, face) Then
                    Dim style = If(bold, If(italic, SKFontStyle.BoldItalic, SKFontStyle.Bold), If(italic, SKFontStyle.Italic, SKFontStyle.Normal))
                    Dim fonts = SKFontManager.Default
                    face = MatchPrintTypeface(family, style)
                    If face Is Nothing OrElse Not String.Equals(face.FamilyName, family, StringComparison.OrdinalIgnoreCase) Then
                        If face Is Nothing Then face = fonts.MatchFamily(Nothing, style)
                        If face Is Nothing Then face = fonts.MatchFamily("Arial", style)
                        If face Is Nothing AndAlso fonts.FontFamilyCount > 0 Then face = fonts.MatchFamily(fonts.GetFamilyName(0), style)
                        If face Is Nothing Then Throw New InvalidOperationException("No usable font is installed for PDF export.")
                        _settings.Report($"Sheet '{_name}' substituted font '{family}' with '{face.FamilyName}'.")
                    End If
                    _typefaces.Add(key, face)
                End If
                Return New SKFont(face, size)
            End Function

            Private Shared Function CanOverflow(style As PdfCellStyle) As Boolean
                Return Not style.Wrap AndAlso Not style.Shrink AndAlso style.Rotation = 0 AndAlso
                    (style.Horizontal = HorizontalAlignmentValues.General OrElse style.Horizontal = HorizontalAlignmentValues.Left)
            End Function

            Private Sub DrawCellText(canvas As SKCanvas, box As SKRect, overflow As SKRect, text As String, value As Object, style As PdfCellStyle)
                If String.IsNullOrEmpty(text) OrElse box.Width <= 2 OrElse box.Height <= 0 Then Return
                Dim horizontal = style.Horizontal
                If horizontal = HorizontalAlignmentValues.General Then
                    horizontal = If(TypeOf value Is Boolean OrElse TypeOf value Is FormulaError, HorizontalAlignmentValues.Center,
                                    If(TypeOf value Is String, HorizontalAlignmentValues.Left, HorizontalAlignmentValues.Right))
                End If
                Dim align = If(horizontal = HorizontalAlignmentValues.Right, SKTextAlign.Right,
                               If(horizontal = HorizontalAlignmentValues.Center OrElse horizontal = HorizontalAlignmentValues.CenterContinuous, SKTextAlign.Center, SKTextAlign.Left))
                If horizontal = HorizontalAlignmentValues.Fill OrElse horizontal = HorizontalAlignmentValues.Justify OrElse
                   horizontal = HorizontalAlignmentValues.Distributed OrElse style.Vertical = VerticalAlignmentValues.Justify OrElse
                   style.Vertical = VerticalAlignmentValues.Distributed Then
                    _settings.Unsupported($"Sheet '{_name}' contains a cell alignment that PDF export approximates.")
                End If
                Dim textX = If(align = SKTextAlign.Right, box.Right - 2 - style.Indent,
                               If(align = SKTextAlign.Center, box.MidX, box.Left + 2 + style.Indent))
                Dim available = Math.Max(1, box.Width - 4 - style.Indent)
                Using font = CreateFont(style.Family, style.Size, style.Bold, style.Italic),
                      paint As New SKPaint With {.Color = style.Ink, .IsAntialias = True}
                    If style.Rotation = 255 Then
                        text = String.Join(vbLf, StringInfo.ParseCombiningCharacters(text).Select(Function(position, index) StringInfo.GetNextTextElement(text, position)))
                    End If
                    Dim lines = text.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Split(ChrW(10)).
                        SelectMany(Function(line) If(style.Wrap, WrapLine(line, font, available), {line})).ToArray()
                    If style.Shrink AndAlso lines.Length = 1 Then
                        Dim measured = font.MeasureText(lines(0))
                        If measured > available Then font.Size = Math.Max(1, font.Size * available / measured)
                    ElseIf lines.Length = 1 AndAlso Not style.Wrap AndAlso style.Rotation = 0 AndAlso
                        (TypeOf value Is Double OrElse TypeOf value Is DateTime) AndAlso font.MeasureText(lines(0)) > available Then
                        Dim hashWidth = Math.Max(1, font.MeasureText("#"))
                        lines(0) = New String("#"c, Math.Max(1, CInt(Math.Floor(available / hashWidth))))
                    End If
                    Dim metrics = font.Metrics
                    Dim lineHeight = metrics.Descent - metrics.Ascent + Math.Max(0, metrics.Leading)
                    Dim inkHeight = metrics.Descent - metrics.Ascent + (lines.Length - 1) * lineHeight
                    Dim baseline = If(style.Vertical = VerticalAlignmentValues.Top, box.Top + 1,
                        If(style.Vertical = VerticalAlignmentValues.Center, box.MidY - inkHeight / 2, box.Bottom - 1 - inkHeight)) - metrics.Ascent
                    canvas.Save()
                    canvas.ClipRect(If(CanOverflow(style), overflow, box))
                    If style.Rotation > 0 AndAlso style.Rotation <= 180 Then
                        Dim degrees = If(style.Rotation <= 90, -style.Rotation, style.Rotation - 90)
                        canvas.RotateDegrees(degrees, box.MidX, box.MidY)
                    End If
                    For Each line In lines
                        canvas.DrawText(line, textX, baseline, align, font, paint)
                        If style.Underline OrElse style.Strike Then
                            Dim length = font.MeasureText(line)
                            Dim left = textX - If(align = SKTextAlign.Center, length / 2, If(align = SKTextAlign.Right, length, 0))
                            paint.StrokeWidth = Math.Max(0.35F, font.Size / 16)
                            If style.Underline Then canvas.DrawLine(left, baseline + 1, left + length, baseline + 1, paint)
                            If style.Strike Then canvas.DrawLine(left, baseline - font.Size / 3, left + length, baseline - font.Size / 3, paint)
                        End If
                        baseline += lineHeight
                    Next
                    canvas.Restore()
                End Using
            End Sub

            Private Shared Iterator Function WrapLine(line As String, font As SKFont, width As Single) As IEnumerable(Of String)
                If font.MeasureText(line) <= width Then
                    Yield line
                    Return
                End If
                Dim characters = StringInfo.ParseCombiningCharacters(line)
                Dim first = 0
                While first < characters.Length
                    Dim lower = first + 1
                    Dim upper = characters.Length
                    While lower < upper
                        Dim candidate = (lower + upper + 1) \ 2
                        Dim finish = If(candidate = characters.Length, line.Length, characters(candidate))
                        If font.MeasureText(line.Substring(characters(first), finish - characters(first))) <= width Then
                            lower = candidate
                        Else
                            upper = candidate - 1
                        End If
                    End While
                    Dim afterLast = lower
                    If afterLast < characters.Length Then
                        For index = afterLast - 1 To first + 1 Step -1
                            If Char.IsWhiteSpace(line(characters(index))) Then
                                afterLast = index + 1
                                Exit For
                            End If
                        Next
                    End If
                    Dim ending = If(afterLast = characters.Length, line.Length, characters(afterLast))
                    Yield line.Substring(characters(first), ending - characters(first)).TrimEnd()
                    first = afterLast
                    While first < characters.Length AndAlso Char.IsWhiteSpace(line(characters(first)))
                        first += 1
                    End While
                End While
            End Function

            Private Shared Sub CollectCellBorders(edges As Dictionary(Of SKRect, BorderPropertiesType), spacers As List(Of SKRect),
                                                  box As SKRect, border As Border, empty As Boolean)
                If empty AndAlso box.Width <= 1 Then spacers.Add(box)
                If border Is Nothing Then Return
                AddBorder(edges, New SKRect(box.Left, box.Top, box.Left, box.Bottom), border.LeftBorder)
                AddBorder(edges, New SKRect(box.Right, box.Top, box.Right, box.Bottom), border.RightBorder)
                AddBorder(edges, New SKRect(box.Left, box.Top, box.Right, box.Top), border.TopBorder)
                AddBorder(edges, New SKRect(box.Left, box.Bottom, box.Right, box.Bottom), border.BottomBorder)
                If If(border.DiagonalDown?.Value, False) Then AddBorder(edges, box, border.DiagonalBorder)
                If If(border.DiagonalUp?.Value, False) Then AddBorder(edges, New SKRect(box.Left, box.Bottom, box.Right, box.Top), border.DiagonalBorder)
            End Sub

            Private Sub CollapseSpacerBorders(edges As Dictionary(Of SKRect, BorderPropertiesType), box As SKRect, bounds As SKRect)
                If box.Left <= bounds.Left Then Return
                Dim left As New SKRect(box.Left, box.Top, box.Left, box.Bottom)
                Dim right As New SKRect(box.Right, box.Top, box.Right, box.Bottom)
                ' Excel shows one rule at the far side of an empty, one-screen-pixel spacer.
                Dim first As BorderPropertiesType = Nothing, second As BorderPropertiesType = Nothing
                If edges.TryGetValue(left, first) AndAlso edges.TryGetValue(right, second) AndAlso
                    first.Style.Value = BorderStyleValues.Thin AndAlso second.Style.Value = BorderStyleValues.Thin AndAlso
                    If(PdfColor(first.Color), SKColors.Black) = If(PdfColor(second.Color), SKColors.Black) Then
                    edges.Remove(left)
                End If
            End Sub

            Private Shared Sub AddBorder(edges As Dictionary(Of SKRect, BorderPropertiesType), edge As SKRect, border As BorderPropertiesType)
                If border?.Style Is Nothing OrElse border.Style.Value = BorderStyleValues.None Then Return
                Dim previous As BorderPropertiesType = Nothing
                If Not edges.TryGetValue(edge, previous) OrElse BorderExtent(border.Style.Value) > BorderExtent(previous.Style.Value) Then
                    edges(edge) = border
                End If
            End Sub

            Private Shared Function BorderStroke(line As BorderStyleValues) As Single
                If line = BorderStyleValues.Hair Then Return 0.3F
                If line = BorderStyleValues.Thin Then Return CSng(8 * ReferencePdfPointsPerDot)
                If line = BorderStyleValues.Thick Then Return 2.25F
                If line = BorderStyleValues.Medium OrElse line = BorderStyleValues.MediumDashed OrElse
                    line = BorderStyleValues.MediumDashDot OrElse line = BorderStyleValues.MediumDashDotDot Then Return 1.5F
                Return 0.75F
            End Function

            Private Shared Function BorderExtent(line As BorderStyleValues) As Single
                Return BorderStroke(line) / 2 + If(line = BorderStyleValues.Double, 0.65F, 0.0F)
            End Function

            Private Sub DrawCellBorder(canvas As SKCanvas, border As BorderPropertiesType, edge As SKRect, bounds As SKRect, paint As SKPaint)
                Dim line = border.Style.Value
                paint.Color = If(PdfColor(border.Color), SKColors.Black)
                paint.StrokeWidth = BorderStroke(line)
                ' Keep the entire outer stroke inside the page grid, including both strokes of a double border.
                Dim inset = BorderExtent(line)
                If edge.Left = edge.Right Then
                    If edge.Left = bounds.Left Then edge.Offset(inset, 0)
                    If edge.Right = bounds.Right Then edge.Offset(-inset, 0)
                ElseIf edge.Top = edge.Bottom Then
                    If edge.Top = bounds.Top Then edge.Offset(0, inset)
                    If edge.Bottom = bounds.Bottom Then edge.Offset(0, -inset)
                End If
                Dim x1 = edge.Left, y1 = edge.Top, x2 = edge.Right, y2 = edge.Bottom
                Dim dash As Single() = Nothing
                If line = BorderStyleValues.Dotted Then dash = {0.6F, 1.2F}
                If line = BorderStyleValues.Dashed OrElse line = BorderStyleValues.MediumDashed Then dash = {3, 2}
                If line = BorderStyleValues.DashDot OrElse line = BorderStyleValues.MediumDashDot OrElse line = BorderStyleValues.SlantDashDot Then dash = {3, 2, 0.75F, 2}
                If line = BorderStyleValues.DashDotDot OrElse line = BorderStyleValues.MediumDashDotDot Then dash = {3, 2, 0.75F, 2, 0.75F, 2}
                Using effect = If(dash Is Nothing, Nothing, SKPathEffect.CreateDash(dash, 0))
                    paint.PathEffect = effect
                    If line = BorderStyleValues.Double Then
                        Dim dx = If(x1 = x2, 0.65F, 0)
                        Dim dy = If(y1 = y2, 0.65F, 0)
                        canvas.DrawLine(x1 - dx, y1 - dy, x2 - dx, y2 - dy, paint)
                        canvas.DrawLine(x1 + dx, y1 + dy, x2 + dx, y2 + dy, paint)
                    Else
                        canvas.DrawLine(x1, y1, x2, y2, paint)
                    End If
                    paint.PathEffect = Nothing
                End Using
            End Sub
        End Class

    End Class

End Namespace
