Imports System.Globalization
Imports System.IO
Imports System.Text.RegularExpressions
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly SinglePrintTitleAxis As New Regex(
            "(?<prefix>!)(?<axis>[RC])(?<index>[1-9][0-9]*)(?=,|$)", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2))

        Private Shared Sub AppendExcel2003DefinedNames(output As DefinedNames, source As XElement, localSheetId As UInteger?)
            For Each element In source.Elements(Excel2003 + "Names").Elements(Excel2003 + "NamedRange")
                Dim name = XmlStyleValue(element, "Name")
                Dim formula = XmlStyleValue(element, "RefersTo")
                If String.IsNullOrWhiteSpace(name) OrElse String.IsNullOrWhiteSpace(formula) Then
                    Throw New InvalidDataException("An Excel XML Spreadsheet defined name is missing its name or formula.")
                End If
                If String.Equals(name, "Print_Titles", StringComparison.OrdinalIgnoreCase) OrElse
                    String.Equals(name, "Print_Area", StringComparison.OrdinalIgnoreCase) OrElse
                    String.Equals(name, "_FilterDatabase", StringComparison.OrdinalIgnoreCase) Then
                    name = "_xlnm." & name
                End If
                If String.Equals(name, "_xlnm.Print_Titles", StringComparison.OrdinalIgnoreCase) Then
                    formula = SinglePrintTitleAxis.Replace(formula, "${prefix}${axis}${index}:${axis}${index}")
                End If
                Dim defined As New DefinedName With {.Name = name, .Text = ConvertExcel2003Formula(formula, 1, 1)}
                If localSheetId.HasValue Then defined.LocalSheetId = localSheetId.Value
                If XmlStyleFlag(element, "Hidden") Then defined.Hidden = True
                output.AppendChild(defined)
            Next
        End Sub

        Private Shared Sub AppendExcel2003Dimensions(worksheet As Worksheet, table As XElement, styles As Dictionary(Of String, UInteger))
            Dim defaultRow = XmlStyleNumber(table, "DefaultRowHeight")
            Dim defaultColumn = XmlStyleNumber(table, "DefaultColumnWidth")
            If defaultRow.HasValue OrElse defaultColumn.HasValue Then
                Dim defaultFormat As New SheetFormatProperties With {.DefaultRowHeight = defaultRow.GetValueOrDefault(15.0)}
                If defaultColumn.HasValue Then defaultFormat.DefaultColumnWidth = Excel2003ColumnWidth(defaultColumn.Value)
                worksheet.AppendChild(defaultFormat)
            End If
            Dim columns As New Columns()
            Dim last As Integer
            For Each source In table.Elements(Excel2003 + "Column")
                Dim first = ReadXmlSpreadsheetIndex(source, "Index", last + 1, last + 1, 256)
                last = first + ReadXmlSpreadsheetIndex(source, "Span", 0, 0, 256 - first)
                Dim column As New Column With {.Min = CUInt(first), .Max = CUInt(last)}
                Dim width = XmlStyleNumber(source, "Width")
                If width.HasValue Then
                    column.Width = Excel2003ColumnWidth(width.Value)
                    column.CustomWidth = True
                End If
                If XmlStyleFlag(source, "Hidden") Then column.Hidden = True
                Dim style As UInteger
                Dim name = XmlStyleValue(source, "StyleID")
                If name IsNot Nothing AndAlso styles.TryGetValue(name, style) Then column.Style = style
                columns.AppendChild(column)
            Next
            If columns.HasChildren Then worksheet.AppendChild(columns)
        End Sub

        Private Shared Function Excel2003ColumnWidth(points As Double) As Double
            ' Legacy widths are measured in points. The modern value includes the cell padding.
            Const digitWidth As Integer = 7
            Return Math.Truncate(RowHeightInPixels(points) * 256.0 / digitWidth) / 256.0
        End Function

        Private Shared Sub SetExcel2003RowLayout(source As XElement, row As Row, styles As Dictionary(Of String, UInteger))
            Dim height = XmlStyleNumber(source, "Height")
            If height.HasValue Then
                row.Height = height.Value
                row.CustomHeight = True
            End If
            If XmlStyleFlag(source, "Hidden") Then row.Hidden = True
            Dim style As UInteger
            Dim name = XmlStyleValue(source, "StyleID")
            If name IsNot Nothing AndAlso styles.TryGetValue(name, style) Then
                row.StyleIndex = style
                row.CustomFormat = True
            End If
        End Sub

        Private Shared Sub AppendExcel2003SheetView(worksheet As Worksheet, options As XElement)
            If options Is Nothing Then Return
            Dim view As New SheetView With {.WorkbookViewId = 0UI}
            If options.Element(Excel2003Options + "Selected") IsNot Nothing Then view.TabSelected = True
            If options.Element(Excel2003Options + "DoNotDisplayGridlines") IsNot Nothing Then view.ShowGridLines = False
            If options.Element(Excel2003Options + "DoNotDisplayHeadings") IsNot Nothing Then view.ShowRowColHeaders = False
            If options.Element(Excel2003Options + "DisplayRightToLeft") IsNot Nothing Then view.RightToLeft = True
            Dim zoom = Excel2003OptionNumber(options, "Zoom")
            If zoom.HasValue AndAlso zoom.Value >= 10 AndAlso zoom.Value <= 400 Then view.ZoomScale = CUInt(zoom.Value)

            If options.Element(Excel2003Options + "FreezePanes") IsNot Nothing Then
                Dim across = Excel2003OptionNumber(options, "SplitVertical").GetValueOrDefault()
                Dim down = Excel2003OptionNumber(options, "SplitHorizontal").GetValueOrDefault()
                If (across > 0 OrElse down > 0) AndAlso across >= 0 AndAlso across <= 255 AndAlso down >= 0 AndAlso down <= 65535 Then
                    Dim firstColumn = Excel2003OptionNumber(options, "LeftColumnRightPane").GetValueOrDefault(across)
                    Dim firstRow = Excel2003OptionNumber(options, "TopRowBottomPane").GetValueOrDefault(down)
                    firstColumn = Math.Max(across, Math.Min(255, firstColumn))
                    firstRow = Math.Max(down, Math.Min(65535, firstRow))
                    Dim active = If(across > 0, If(down > 0, PaneValues.BottomRight, PaneValues.TopRight), PaneValues.BottomLeft)
                    Dim pane As New Pane With {.State = PaneStateValues.Frozen, .ActivePane = active,
                        .TopLeftCell = ExcelCell.LocalCellAddress(CInt(firstRow), CInt(firstColumn))}
                    If across > 0 Then pane.HorizontalSplit = across
                    If down > 0 Then pane.VerticalSplit = down
                    view.AppendChild(pane)
                End If
            End If
            worksheet.AppendChild(New SheetViews(view))
        End Sub

        Private Shared Sub AppendExcel2003PageLayout(worksheet As Worksheet, options As XElement, germanCodes As Boolean)
            If options Is Nothing Then Return
            Dim page = options.Element(Excel2003Options + "PageSetup")
            Dim layout = page?.Element(Excel2003Options + "Layout")
            Dim margins = page?.Element(Excel2003Options + "PageMargins")
            Dim header = page?.Element(Excel2003Options + "Header")
            Dim footer = page?.Element(Excel2003Options + "Footer")
            Dim print = options.Element(Excel2003Options + "Print")
            Dim fit = options.Element(Excel2003Options + "FitToPage") IsNot Nothing
            If fit Then
                worksheet.PrependChild(New SheetProperties(New PageSetupProperties With {.FitToPage = True}))
            End If
            If print IsNot Nothing OrElse layout IsNot Nothing Then
                worksheet.AppendChild(New PrintOptions With {
                    .GridLines = print?.Element(Excel2003Options + "Gridlines") IsNot Nothing,
                    .Headings = print?.Element(Excel2003Options + "RowColHeadings") IsNot Nothing,
                    .HorizontalCentered = Excel2003AttributeFlag(layout, "CenterHorizontal"),
                    .VerticalCentered = Excel2003AttributeFlag(layout, "CenterVertical")
                })
            End If
            If page IsNot Nothing Then
                worksheet.AppendChild(New PageMargins With {
                    .Left = ReadExcel2003Number(Excel2003Attribute(margins, "Left")).GetValueOrDefault(0.7),
                    .Right = ReadExcel2003Number(Excel2003Attribute(margins, "Right")).GetValueOrDefault(0.7),
                    .Top = ReadExcel2003Number(Excel2003Attribute(margins, "Top")).GetValueOrDefault(0.75),
                    .Bottom = ReadExcel2003Number(Excel2003Attribute(margins, "Bottom")).GetValueOrDefault(0.75),
                    .Header = ReadExcel2003Number(Excel2003Attribute(header, "Margin")).GetValueOrDefault(0.3),
                    .Footer = ReadExcel2003Number(Excel2003Attribute(footer, "Margin")).GetValueOrDefault(0.3)
                })
            End If
            If page IsNot Nothing OrElse print IsNot Nothing OrElse fit Then
                Dim setup As New PageSetup()
                Select Case Excel2003Attribute(layout, "Orientation")
                    Case "Landscape" : setup.Orientation = OrientationValues.Landscape
                    Case "Portrait" : setup.Orientation = OrientationValues.Portrait
                End Select
                Dim paper = Excel2003OptionNumber(print, "PaperSizeIndex")
                If paper.HasValue Then setup.PaperSize = CUInt(paper.Value)
                Dim horizontalDpi = Excel2003OptionNumber(print, "HorizontalResolution")
                Dim verticalDpi = Excel2003OptionNumber(print, "VerticalResolution")
                If horizontalDpi.HasValue Then setup.HorizontalDpi = CUInt(horizontalDpi.Value)
                If verticalDpi.HasValue Then setup.VerticalDpi = CUInt(verticalDpi.Value)
                Dim scale = Excel2003OptionNumber(print, "Scale")
                If scale.HasValue AndAlso Not fit Then setup.Scale = CUInt(scale.Value)
                If fit Then
                    setup.FitToWidth = CUInt(Excel2003OptionNumber(print, "FitWidth").GetValueOrDefault(1))
                    setup.FitToHeight = CUInt(Excel2003OptionNumber(print, "FitHeight").GetValueOrDefault(1))
                End If
                worksheet.AppendChild(setup)
            End If
            Dim headerText = Excel2003Attribute(header, "Data")
            Dim footerText = Excel2003Attribute(footer, "Data")
            If headerText IsNot Nothing OrElse footerText IsNot Nothing Then
                Dim output As New HeaderFooter()
                If headerText IsNot Nothing Then output.OddHeader = New OddHeader(ConvertExcel2003HeaderFooter(headerText, germanCodes))
                If footerText IsNot Nothing Then output.OddFooter = New OddFooter(ConvertExcel2003HeaderFooter(footerText, germanCodes))
                worksheet.AppendChild(output)
            End If
        End Sub

        Private Shared ReadOnly Excel2003HeaderTokens As New Regex(
            "&&|&""[^""]*""|&(?<letter>[A-Z])", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(2))

        Private Shared Function ConvertExcel2003HeaderFooter(value As String, germanCodes As Boolean) As String
            If Not germanCodes Then Return value
            Return Excel2003HeaderTokens.Replace(value,
                Function(token)
                    If Not token.Groups("letter").Success Then Return token.Value
                    Dim letter = token.Groups("letter").Value(0)
                    Select Case letter
                        Case "A"c : Return "&N"
                        Case "B"c : Return "&A"
                        Case "C"c : Return "&H"
                        Case "F"c : Return "&B"
                        Case "G"c : Return "&O"
                        Case "H"c : Return "&S"
                        Case "I"c : Return "&G"
                        Case "K"c : Return "&I"
                        Case "M"c : Return "&K"
                        Case "N"c : Return "&F"
                        Case "P"c : Return "&Z"
                        Case "S"c : Return "&P"
                        Case "T"c : Return "&U"
                        Case "U"c : Return "&T"
                        Case "Z"c : Return "&C"
                    End Select
                    Return token.Value
                End Function)
        End Function

        Private Shared Sub AppendExcel2003PageBreaks(worksheet As Worksheet, source As XElement)
            If source Is Nothing Then Return
            Dim rows As New RowBreaks()
            For Each item In source.Elements(Excel2003Options + "RowBreaks").Elements(Excel2003Options + "RowBreak")
                rows.AppendChild(Excel2003PageBreak(item, "Row", "Col", 255, 65535))
            Next
            If rows.HasChildren Then
                rows.Count = CUInt(rows.ChildElements.Count)
                rows.ManualBreakCount = rows.Count.Value
                worksheet.AppendChild(rows)
            End If
            Dim columns As New ColumnBreaks()
            For Each item In source.Elements(Excel2003Options + "ColBreaks").Elements(Excel2003Options + "ColBreak")
                columns.AppendChild(Excel2003PageBreak(item, "Column", "Row", 65535, 255))
            Next
            If columns.HasChildren Then
                columns.Count = CUInt(columns.ChildElements.Count)
                columns.ManualBreakCount = columns.Count.Value
                worksheet.AppendChild(columns)
            End If
        End Sub

        Private Shared Function Excel2003PageBreak(source As XElement, axis As String, spanAxis As String,
                                                   maxSpan As UInteger, maxId As UInteger) As Break
            Dim coordinate = Excel2003OptionNumber(source, axis)
            If Not coordinate.HasValue AndAlso axis = "Column" Then coordinate = Excel2003OptionNumber(source, "Col")
            Dim id = coordinate.GetValueOrDefault(-1)
            Dim start = Excel2003OptionNumber(source, spanAxis & "Start").GetValueOrDefault(0)
            Dim finish = Excel2003OptionNumber(source, spanAxis & "End").GetValueOrDefault(maxSpan)
            If id < 0 OrElse id > maxId OrElse start < 0 OrElse finish < start OrElse finish > maxSpan Then
                Throw New InvalidDataException("Invalid Excel XML Spreadsheet page break.")
            End If
            Return New Break With {.Id = CUInt(id), .Min = CUInt(start), .Max = CUInt(finish), .ManualPageBreak = True}
        End Function

        Private Shared Function Excel2003Attribute(element As XElement, name As String) As String
            Return CStr(element?.Attribute(Excel2003Options + name))
        End Function

        Private Shared Function Excel2003AttributeFlag(element As XElement, name As String) As Boolean
            Dim value = Excel2003Attribute(element, name)
            Return value = "1" OrElse String.Equals(value, "true", StringComparison.OrdinalIgnoreCase)
        End Function

        Private Shared Function Excel2003OptionNumber(element As XElement, name As String) As Double?
            Return ReadExcel2003Number(CStr(element?.Element(Excel2003Options + name)))
        End Function

    End Class

End Namespace
