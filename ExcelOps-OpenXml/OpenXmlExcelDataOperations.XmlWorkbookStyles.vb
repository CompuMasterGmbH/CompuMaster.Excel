Imports System.Globalization
Imports System.IO
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared Function ImportExcel2003Styles(root As XElement, workbook As WorkbookPart) As Dictionary(Of String, UInteger)
            Dim styles As New Dictionary(Of String, UInteger)(StringComparer.Ordinal) From {{"Default", 0UI}}
            Dim declared As New Dictionary(Of String, XElement)(StringComparer.Ordinal)
            For Each style In root.Elements(Excel2003 + "Styles").Elements(Excel2003 + "Style")
                Dim id = XmlStyleValue(style, "ID")
                If String.IsNullOrEmpty(id) OrElse declared.ContainsKey(id) Then Throw New InvalidDataException("Invalid Excel XML Spreadsheet style identifier.")
                declared.Add(id, style)
            Next
            If declared.Count = 0 Then Return styles
            Dim fonts As New Fonts()
            Dim fills As New Fills(New Fill(New PatternFill With {.PatternType = PatternValues.None}),
                                   New Fill(New PatternFill With {.PatternType = PatternValues.Gray125}))
            Dim borders As New Borders(New Border())
            Dim formats As New NumberingFormats()
            Dim cellFormats As New CellFormats()
            Dim normal = ReadExcel2003Style(XElementOrNothing(declared, "Default"), New CellFormat With {.FillId = 0UI, .BorderId = 0UI, .NumberFormatId = 0UI},
                fonts, fills, borders, formats)
            If normal.FontId Is Nothing Then
                normal.FontId = 0UI
                fonts.AppendChild(New Font(New FontName With {.Val = "Arial"}, New FontSize With {.Val = 10.0}))
            End If
            normal.FormatId = 0UI
            cellFormats.AppendChild(normal)
            For Each id In declared.Keys
                ResolveExcel2003Style(id, declared, styles, cellFormats, fonts, fills, borders, formats, 0)
            Next
            Dim stylesheet As New Stylesheet()
            If formats.HasChildren Then stylesheet.AppendChild(formats)
            Dim normalBase = DirectCast(normal.CloneNode(True), CellFormat)
            normalBase.FormatId = Nothing
            Dim namedFormats As New CellStyleFormats(normalBase)
            Dim namedStyles As New CellStyles(New CellStyle With {.Name = "Normal", .FormatId = 0UI, .BuiltinId = 0UI})
            Dim usedNames As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {"Normal"}
            For Each item In declared
                Dim name = XmlStyleValue(item.Value, "Name")
                If item.Key = "Default" OrElse String.IsNullOrWhiteSpace(name) OrElse Not usedNames.Add(name) Then Continue For
                Dim cellFormat = DirectCast(cellFormats.ChildElements(CInt(styles(item.Key))), CellFormat)
                Dim template = DirectCast(cellFormat.CloneNode(True), CellFormat)
                template.FormatId = Nothing
                Dim templateIndex = CUInt(namedFormats.ChildElements.Count)
                namedFormats.AppendChild(template)
                namedStyles.AppendChild(New CellStyle With {.Name = name, .FormatId = templateIndex})
                cellFormat.FormatId = templateIndex
            Next
            stylesheet.Append(fonts, fills, borders, namedFormats, cellFormats, namedStyles)
            workbook.AddNewPart(Of WorkbookStylesPart)().Stylesheet = stylesheet
            Return styles
        End Function

        Private Shared Function XElementOrNothing(elements As Dictionary(Of String, XElement), id As String) As XElement
            Dim element As XElement = Nothing
            elements.TryGetValue(id, element)
            Return element
        End Function

        Private Shared Function ResolveExcel2003Style(id As String, declared As Dictionary(Of String, XElement), styles As Dictionary(Of String, UInteger),
                                                     cellFormats As CellFormats, fonts As Fonts, fills As Fills, borders As Borders,
                                                     formats As NumberingFormats, depth As Integer) As UInteger
            Dim index As UInteger
            If styles.TryGetValue(id, index) Then Return index
            Dim declaration = XElementOrNothing(declared, id)
            If declaration Is Nothing OrElse depth >= 64 Then Throw New InvalidDataException("Invalid Excel XML Spreadsheet style inheritance.")
            Dim parent = If(XmlStyleValue(declaration, "Parent"), "Default")
            Dim parentIndex = ResolveExcel2003Style(parent, declared, styles, cellFormats, fonts, fills, borders, formats, depth + 1)
            Dim inherited = DirectCast(cellFormats.ChildElements(CInt(parentIndex)).CloneNode(True), CellFormat)
            Dim converted = ReadExcel2003Style(declaration, inherited, fonts, fills, borders, formats)
            index = CUInt(cellFormats.ChildElements.Count)
            styles.Add(id, index)
            cellFormats.AppendChild(converted)
            Return index
        End Function

        Private Shared Function ReadExcel2003Style(element As XElement, format As CellFormat, fonts As Fonts, fills As Fills,
                                                  borders As Borders, formats As NumberingFormats) As CellFormat
            If element Is Nothing Then Return format
            Dim numberFormat = element.Element(Excel2003 + "NumberFormat")
            If numberFormat IsNot Nothing Then
                Dim code = XmlStyleValue(numberFormat, "Format")
                Dim builtin = Excel2003BuiltInNumberFormat(code)
                format.NumberFormatId = builtin.GetValueOrDefault()
                If Not builtin.HasValue AndAlso Not String.IsNullOrEmpty(code) Then
                    Dim existing = formats.Elements(Of NumberingFormat)().FirstOrDefault(Function(item) item.FormatCode.Value = code)
                    If existing Is Nothing Then
                        existing = formats.AppendChild(New NumberingFormat With {.NumberFormatId = 164UI + CUInt(formats.ChildElements.Count), .FormatCode = code})
                    End If
                    format.NumberFormatId = existing.NumberFormatId.Value
                End If
                format.ApplyNumberFormat = True
            End If

            Dim sourceFont = element.Element(Excel2003 + "Font")
            If sourceFont IsNot Nothing Then
                Dim font = If(format.FontId Is Nothing, New Font(), DirectCast(fonts.ChildElements(CInt(format.FontId.Value)).CloneNode(True), Font))
                ApplyExcel2003Font(sourceFont, font)
                format.FontId = CUInt(fonts.ChildElements.Count)
                fonts.AppendChild(font)
                format.ApplyFont = True
            End If
            Dim interior = element.Element(Excel2003 + "Interior")
            If interior IsNot Nothing Then
                Dim pattern As New PatternFill With {.PatternType = Excel2003FillPattern(XmlStyleValue(interior, "Pattern"))}
                Dim foreground = Excel2003Color(XmlStyleValue(interior, "Color"))
                Dim background = Excel2003Color(XmlStyleValue(interior, "PatternColor"))
                If pattern.PatternType.Value <> PatternValues.Solid AndAlso background IsNot Nothing Then
                    If foreground IsNot Nothing Then pattern.BackgroundColor = New BackgroundColor With {.Rgb = foreground}
                    pattern.ForegroundColor = New ForegroundColor With {.Rgb = background}
                ElseIf foreground IsNot Nothing Then
                    pattern.ForegroundColor = New ForegroundColor With {.Rgb = foreground}
                End If
                format.FillId = CUInt(fills.ChildElements.Count)
                fills.AppendChild(New Fill(pattern))
                format.ApplyFill = True
            End If

            Dim sourceBorders = element.Element(Excel2003 + "Borders")
            If sourceBorders IsNot Nothing Then
                Dim border = DirectCast(borders.ChildElements(CInt(If(format.BorderId?.Value, 0UI))).CloneNode(True), Border)
                For Each source In sourceBorders.Elements(Excel2003 + "Border")
                    Select Case XmlStyleValue(source, "Position")
                        Case "Left" : border.LeftBorder = ReadExcel2003Border(Of LeftBorder)(source)
                        Case "Right" : border.RightBorder = ReadExcel2003Border(Of RightBorder)(source)
                        Case "Top" : border.TopBorder = ReadExcel2003Border(Of TopBorder)(source)
                        Case "Bottom" : border.BottomBorder = ReadExcel2003Border(Of BottomBorder)(source)
                        Case "DiagonalLeft", "DiagonalRight"
                            If XmlStyleValue(source, "Position") = "DiagonalLeft" Then
                                border.DiagonalDown = True
                            Else
                                border.DiagonalUp = True
                            End If
                            border.DiagonalBorder = ReadExcel2003Border(Of DiagonalBorder)(source)
                    End Select
                Next
                format.BorderId = CUInt(borders.ChildElements.Count)
                borders.AppendChild(border)
                format.ApplyBorder = True
            End If

            Dim sourceAlignment = element.Element(Excel2003 + "Alignment")
            If sourceAlignment IsNot Nothing Then
                Dim alignment = If(format.Alignment, New Alignment())
                Dim horizontal = XmlStyleValue(sourceAlignment, "Horizontal")
                Dim vertical = XmlStyleValue(sourceAlignment, "Vertical")
                If horizontal IsNot Nothing Then
                    If horizontal = "CenterAcrossSelection" Then horizontal = "CenterContinuous"
                    If horizontal = "Automatic" Then horizontal = "General"
                    alignment.Horizontal = New EnumValue(Of HorizontalAlignmentValues) With {.InnerText = LowerInitial(horizontal)}
                End If
                If vertical IsNot Nothing Then alignment.Vertical = New EnumValue(Of VerticalAlignmentValues) With {.InnerText = LowerInitial(vertical)}
                If XmlStyleValue(sourceAlignment, "WrapText") IsNot Nothing Then alignment.WrapText = XmlStyleFlag(sourceAlignment, "WrapText")
                If XmlStyleValue(sourceAlignment, "ShrinkToFit") IsNot Nothing Then alignment.ShrinkToFit = XmlStyleFlag(sourceAlignment, "ShrinkToFit")
                If XmlStyleValue(sourceAlignment, "Indent") IsNot Nothing Then alignment.Indent = CUInt(XmlStyleNumber(sourceAlignment, "Indent").GetValueOrDefault())
                Dim rotate = XmlStyleNumber(sourceAlignment, "Rotate")
                If XmlStyleFlag(sourceAlignment, "VerticalText") Then
                    alignment.TextRotation = 255UI
                ElseIf rotate.HasValue Then
                    alignment.TextRotation = CUInt(If(rotate.Value < 0, 90 - rotate.Value, rotate.Value))
                End If
                Select Case XmlStyleValue(sourceAlignment, "ReadingOrder")
                    Case "LeftToRight" : alignment.ReadingOrder = 1UI
                    Case "RightToLeft" : alignment.ReadingOrder = 2UI
                End Select
                format.Alignment = alignment
                format.ApplyAlignment = True
            End If

            Dim sourceProtection = element.Element(Excel2003 + "Protection")
            If sourceProtection IsNot Nothing Then
                Dim protection = If(format.Protection, New Protection())
                If XmlStyleValue(sourceProtection, "Protected") IsNot Nothing Then protection.Locked = XmlStyleFlag(sourceProtection, "Protected")
                If XmlStyleValue(sourceProtection, "HideFormula") IsNot Nothing Then protection.Hidden = XmlStyleFlag(sourceProtection, "HideFormula")
                format.Protection = protection
                format.ApplyProtection = True
            End If
            Return format
        End Function

        Private Shared Function Excel2003BuiltInNumberFormat(name As String) As UInteger?
            Select Case name
                Case Nothing, "", "General", "General Number" : Return 0UI
                Case "Fixed" : Return 2UI
                Case "Standard", "Standard (#,##0.00)" : Return 4UI
                Case "Percent" : Return 10UI
                Case "Scientific" : Return 11UI
                Case "Short Date" : Return 14UI
                Case "Medium Date" : Return 15UI
                Case "Short Time" : Return 20UI
                Case "Medium Time" : Return 18UI
                Case "Long Time" : Return 19UI
                Case "General Date" : Return 22UI
                Case Else : Return Nothing
            End Select
        End Function

        Private Shared Sub ApplyExcel2003Font(source As XElement, font As Font)
            Dim name = XmlStyleValue(source, "FontName")
            If name IsNot Nothing Then font.FontName = New FontName With {.Val = name}
            Dim size = XmlStyleNumber(source, "Size")
            If size.HasValue Then font.FontSize = New FontSize With {.Val = size.Value}
            Dim color = Excel2003Color(XmlStyleValue(source, "Color"))
            If color IsNot Nothing Then font.Color = New Color With {.Rgb = color}
            If XmlStyleValue(source, "Bold") IsNot Nothing Then font.Bold = New Bold With {.Val = XmlStyleFlag(source, "Bold")}
            If XmlStyleValue(source, "Italic") IsNot Nothing Then font.Italic = New Italic With {.Val = XmlStyleFlag(source, "Italic")}
            If XmlStyleValue(source, "StrikeThrough") IsNot Nothing Then font.Strike = New Strike With {.Val = XmlStyleFlag(source, "StrikeThrough")}
            If XmlStyleValue(source, "Outline") IsNot Nothing Then font.Outline = New Outline With {.Val = XmlStyleFlag(source, "Outline")}
            If XmlStyleValue(source, "Shadow") IsNot Nothing Then font.Shadow = New Shadow With {.Val = XmlStyleFlag(source, "Shadow")}
            Dim underline = XmlStyleValue(source, "Underline")
            If underline IsNot Nothing Then font.Underline = New Underline With {.Val = New EnumValue(Of UnderlineValues) With {.InnerText = LowerInitial(underline)}}
            Dim vertical = XmlStyleValue(source, "VerticalAlign")
            If vertical IsNot Nothing Then font.VerticalTextAlignment = New VerticalTextAlignment With {
                .Val = New EnumValue(Of VerticalAlignmentRunValues) With {.InnerText = LowerInitial(vertical)}}
        End Sub

        Private Shared Function ReadExcel2003Border(Of T As {BorderPropertiesType, New})(source As XElement) As T
            Dim weight = XmlStyleNumber(source, "Weight").GetValueOrDefault(1)
            Dim style As BorderStyleValues
            Select Case XmlStyleValue(source, "LineStyle")
                Case "Continuous"
                    style = If(weight >= 3, BorderStyleValues.Thick, If(weight = 2, BorderStyleValues.Medium, If(weight = 0, BorderStyleValues.Hair, BorderStyleValues.Thin)))
                Case "Dash" : style = If(weight >= 2, BorderStyleValues.MediumDashed, BorderStyleValues.Dashed)
                Case "Dot" : style = BorderStyleValues.Dotted
                Case "DashDot" : style = If(weight >= 2, BorderStyleValues.MediumDashDot, BorderStyleValues.DashDot)
                Case "DashDotDot" : style = If(weight >= 2, BorderStyleValues.MediumDashDotDot, BorderStyleValues.DashDotDot)
                Case "Double" : style = BorderStyleValues.Double
                Case "SlantDashDot" : style = BorderStyleValues.SlantDashDot
                Case Else : style = BorderStyleValues.None
            End Select
            Dim border As New T With {.Style = style}
            Dim color = Excel2003Color(XmlStyleValue(source, "Color"))
            If color IsNot Nothing Then border.Color = New Color With {.Rgb = color}
            Return border
        End Function

        Private Shared Function Excel2003FillPattern(pattern As String) As PatternValues
            Select Case pattern
                Case "Solid" : Return PatternValues.Solid
                Case "Gray75" : Return PatternValues.DarkGray
                Case "Gray50" : Return PatternValues.MediumGray
                Case "Gray25" : Return PatternValues.LightGray
                Case "Gray125" : Return PatternValues.Gray125
                Case "Gray0625" : Return PatternValues.Gray0625
                Case "HorzStripe" : Return PatternValues.DarkHorizontal
                Case "VertStripe" : Return PatternValues.DarkVertical
                Case "ReverseDiagStripe" : Return PatternValues.DarkDown
                Case "DiagStripe" : Return PatternValues.DarkUp
                Case "DiagCross" : Return PatternValues.DarkGrid
                Case "ThickDiagCross" : Return PatternValues.DarkTrellis
                Case "ThinHorzStripe" : Return PatternValues.LightHorizontal
                Case "ThinVertStripe" : Return PatternValues.LightVertical
                Case "ThinReverseDiagStripe" : Return PatternValues.LightDown
                Case "ThinDiagStripe" : Return PatternValues.LightUp
                Case "ThinHorzCross" : Return PatternValues.LightGrid
                Case "ThinDiagCross" : Return PatternValues.LightTrellis
                Case Else : Return PatternValues.None
            End Select
        End Function

        Private Shared Function Excel2003Color(value As String) As String
            If value Is Nothing OrElse value.Length <> 7 OrElse value(0) <> "#"c Then Return Nothing
            Dim rgb As UInteger
            If Not UInteger.TryParse(value.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, rgb) Then
                Throw New InvalidDataException("Invalid Excel XML Spreadsheet color.")
            End If
            Return "FF" & rgb.ToString("X6", CultureInfo.InvariantCulture)
        End Function

        Private Shared Function LowerInitial(value As String) As String
            Return If(value.Length = 0, value, Char.ToLowerInvariant(value(0)) & value.Substring(1))
        End Function

        Private Shared Function XmlStyleValue(source As XElement, name As String) As String
            Return CStr(source?.Attribute(Excel2003 + name))
        End Function

        Private Shared Function XmlStyleFlag(source As XElement, name As String) As Boolean
            Dim value = XmlStyleValue(source, name)
            Return value = "1" OrElse String.Equals(value, "true", StringComparison.OrdinalIgnoreCase)
        End Function

        Private Shared Function XmlStyleNumber(source As XElement, name As String) As Double?
            Return ReadExcel2003Number(XmlStyleValue(source, name))
        End Function

        Private Shared Function ReadExcel2003Number(value As String) As Double?
            If value Is Nothing Then Return Nothing
            Dim result As Double
            If Not Double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, result) OrElse Double.IsInfinity(result) OrElse Double.IsNaN(result) Then
                Throw New InvalidDataException("Invalid Excel XML Spreadsheet layout number.")
            End If
            Return result
        End Function

    End Class

End Namespace
