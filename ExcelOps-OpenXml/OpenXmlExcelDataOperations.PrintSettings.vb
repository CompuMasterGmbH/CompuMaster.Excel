Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the stored print settings of a worksheet.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>A detached print settings snapshot.</returns>
        Public Function GetWorksheetPrintSettings(sheetName As String) As ExcelWorksheetPrintSettings
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName).Worksheet
                Dim book = WorkbookPart.Workbook
                Dim scope = GetDefinedNameScope(book, sheetName)
                Dim setup = worksheet.GetFirstChild(Of PageSetup)()
                Dim margins = worksheet.GetFirstChild(Of PageMargins)()
                Dim printing = worksheet.GetFirstChild(Of PrintOptions)()
                Dim header = worksheet.GetFirstChild(Of HeaderFooter)()
                Return New ExcelWorksheetPrintSettings With {
                    .PrintArea = FindScopedName(book, "_xlnm.Print_Area", scope)?.Text,
                    .PrintTitles = FindScopedName(book, "_xlnm.Print_Titles", scope)?.Text,
                    .PaperSize = setup?.PaperSize?.Value,
                    .Landscape = If(setup?.Orientation Is Nothing, Nothing, CType(setup.Orientation.Value = OrientationValues.Landscape, Boolean?)),
                    .Scale = setup?.Scale?.Value,
                    .FitToPage = worksheet.SheetProperties?.PageSetupProperties?.FitToPage?.Value,
                    .FitToWidth = setup?.FitToWidth?.Value, .FitToHeight = setup?.FitToHeight?.Value,
                    .PrintAcrossThenDown = If(setup?.PageOrder Is Nothing, Nothing, CType(setup.PageOrder.Value = PageOrderValues.OverThenDown, Boolean?)),
                    .LeftMargin = margins?.Left?.Value, .RightMargin = margins?.Right?.Value,
                    .TopMargin = margins?.Top?.Value, .BottomMargin = margins?.Bottom?.Value,
                    .HeaderMargin = margins?.Header?.Value, .FooterMargin = margins?.Footer?.Value,
                    .Header = header?.OddHeader?.Text, .Footer = header?.OddFooter?.Text,
                    .FirstPageHeader = header?.FirstHeader?.Text, .FirstPageFooter = header?.FirstFooter?.Text,
                    .EvenPageHeader = header?.EvenHeader?.Text, .EvenPageFooter = header?.EvenFooter?.Text,
                    .DifferentFirstPage = header?.DifferentFirst?.Value, .DifferentOddAndEvenPages = header?.DifferentOddEven?.Value,
                    .Gridlines = printing?.GridLines?.Value, .Headings = printing?.Headings?.Value,
                    .CenterHorizontally = printing?.HorizontalCentered?.Value, .CenterVertically = printing?.VerticalCentered?.Value,
                    .RowBreaks = ReadManualSheetBreaks(worksheet.GetFirstChild(Of RowBreaks)()),
                    .ColumnBreaks = ReadManualSheetBreaks(worksheet.GetFirstChild(Of ColumnBreaks)())
                }
            End Using
        End Function

        ''' <summary>Changes selected stored worksheet print settings.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="settings">Fields to update. Empty break lists clear the manual breaks on that axis.</param>
        ''' <remarks>Headers and footers use Excel's control-string syntax. Enable the corresponding page option to use a first-page or even-page variant.</remarks>
        Public Sub SetWorksheetPrintSettings(sheetName As String, settings As ExcelWorksheetPrintSettings)
            If settings Is Nothing Then Throw New ArgumentNullException(NameOf(settings))
            If settings.Scale.HasValue AndAlso (settings.Scale.Value < 10UI OrElse settings.Scale.Value > 400UI) Then
                Throw New ArgumentOutOfRangeException(NameOf(settings), "Expected a print scale from 10 through 400.")
            End If
            Dim rowBreaks = ValidatePrintBreaks(settings.RowBreaks, RowCount)
            Dim columnBreaks = ValidatePrintBreaks(settings.ColumnBreaks, ColumnCount)
            Dim margins = {settings.LeftMargin, settings.RightMargin, settings.TopMargin, settings.BottomMargin, settings.HeaderMargin, settings.FooterMargin}
            If margins.Any(Function(value) value.HasValue AndAlso (Double.IsNaN(value.Value) OrElse Double.IsInfinity(value.Value) OrElse value.Value < 0)) Then
                Throw New ArgumentOutOfRangeException(NameOf(settings), "Expected finite nonnegative print margins.")
            End If
            Dim area = OptionalStoredRuleFormula(settings.PrintArea)
            Dim titles = OptionalStoredRuleFormula(settings.PrintTitles)
            Dim headerText = FitRuleText(settings.Header, 255)
            Dim footerText = FitRuleText(settings.Footer, 255)
            Dim firstHeader = FitRuleText(settings.FirstPageHeader, 255)
            Dim firstFooter = FitRuleText(settings.FirstPageFooter, 255)
            Dim evenHeader = FitRuleText(settings.EvenPageHeader, 255)
            Dim evenFooter = FitRuleText(settings.EvenPageFooter, 255)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim worksheet = part.Worksheet
                Dim workbook = WorkbookPart.Workbook
                Dim scope = GetDefinedNameScope(workbook, sheetName).Value
                If settings.PrintArea IsNot Nothing Then SetWorksheetPrintName(workbook, scope, "_xlnm.Print_Area", area)
                If settings.PrintTitles IsNot Nothing Then SetWorksheetPrintName(workbook, scope, "_xlnm.Print_Titles", titles)
                If settings.FitToPage.HasValue Then
                    If worksheet.SheetProperties Is Nothing Then worksheet.AddChild(New SheetProperties())
                    If worksheet.SheetProperties.PageSetupProperties Is Nothing Then worksheet.SheetProperties.PageSetupProperties = New PageSetupProperties()
                    worksheet.SheetProperties.PageSetupProperties.FitToPage = settings.FitToPage.Value
                End If
                If settings.PaperSize.HasValue OrElse settings.Landscape.HasValue OrElse settings.Scale.HasValue OrElse
                    settings.FitToWidth.HasValue OrElse settings.FitToHeight.HasValue OrElse settings.PrintAcrossThenDown.HasValue Then
                    Dim setup = WorksheetPrintElement(Of PageSetup)(worksheet)
                    If settings.PaperSize.HasValue Then setup.PaperSize = settings.PaperSize.Value
                    If settings.Landscape.HasValue Then setup.Orientation = If(settings.Landscape.Value, OrientationValues.Landscape, OrientationValues.Portrait)
                    If settings.Scale.HasValue Then setup.Scale = settings.Scale.Value
                    If settings.FitToWidth.HasValue Then setup.FitToWidth = settings.FitToWidth.Value
                    If settings.FitToHeight.HasValue Then setup.FitToHeight = settings.FitToHeight.Value
                    If settings.PrintAcrossThenDown.HasValue Then setup.PageOrder = If(settings.PrintAcrossThenDown.Value, PageOrderValues.OverThenDown, PageOrderValues.DownThenOver)
                End If
                If margins.Any(Function(value) value.HasValue) Then
                    Dim page = WorksheetPrintElement(Of PageMargins)(worksheet)
                    page.Left = If(settings.LeftMargin, If(page.Left?.Value, 0.7))
                    page.Right = If(settings.RightMargin, If(page.Right?.Value, 0.7))
                    page.Top = If(settings.TopMargin, If(page.Top?.Value, 0.75))
                    page.Bottom = If(settings.BottomMargin, If(page.Bottom?.Value, 0.75))
                    page.Header = If(settings.HeaderMargin, If(page.Header?.Value, 0.3))
                    page.Footer = If(settings.FooterMargin, If(page.Footer?.Value, 0.3))
                End If
                If headerText IsNot Nothing OrElse footerText IsNot Nothing OrElse
                   firstHeader IsNot Nothing OrElse firstFooter IsNot Nothing OrElse evenHeader IsNot Nothing OrElse evenFooter IsNot Nothing OrElse
                   settings.DifferentFirstPage.HasValue OrElse settings.DifferentOddAndEvenPages.HasValue Then
                    Dim header = WorksheetPrintElement(Of HeaderFooter)(worksheet)
                    If headerText IsNot Nothing Then header.OddHeader = If(headerText.Length = 0, Nothing, New OddHeader(headerText))
                    If footerText IsNot Nothing Then header.OddFooter = If(footerText.Length = 0, Nothing, New OddFooter(footerText))
                    If firstHeader IsNot Nothing Then header.FirstHeader = If(firstHeader.Length = 0, Nothing, New FirstHeader(firstHeader))
                    If firstFooter IsNot Nothing Then header.FirstFooter = If(firstFooter.Length = 0, Nothing, New FirstFooter(firstFooter))
                    If evenHeader IsNot Nothing Then header.EvenHeader = If(evenHeader.Length = 0, Nothing, New EvenHeader(evenHeader))
                    If evenFooter IsNot Nothing Then header.EvenFooter = If(evenFooter.Length = 0, Nothing, New EvenFooter(evenFooter))
                    If settings.DifferentFirstPage.HasValue Then header.DifferentFirst = settings.DifferentFirstPage.Value
                    If settings.DifferentOddAndEvenPages.HasValue Then header.DifferentOddEven = settings.DifferentOddAndEvenPages.Value
                End If
                If settings.Gridlines.HasValue OrElse settings.Headings.HasValue OrElse settings.CenterHorizontally.HasValue OrElse settings.CenterVertically.HasValue Then
                    Dim printing = WorksheetPrintElement(Of PrintOptions)(worksheet)
                    If settings.Gridlines.HasValue Then printing.GridLines = settings.Gridlines.Value
                    If settings.Headings.HasValue Then printing.Headings = settings.Headings.Value
                    If settings.CenterHorizontally.HasValue Then printing.HorizontalCentered = settings.CenterHorizontally.Value
                    If settings.CenterVertically.HasValue Then printing.VerticalCentered = settings.CenterVertically.Value
                End If
                If rowBreaks IsNot Nothing Then SetManualSheetBreaks(Of RowBreaks)(worksheet, rowBreaks, ColumnCount - 1)
                If columnBreaks IsNot Nothing Then SetManualSheetBreaks(Of ColumnBreaks)(worksheet, columnBreaks, RowCount - 1)
                _changedSheets.Add(part)
            End Using
        End Sub

        Private Sub SetWorksheetPrintName(workbook As Workbook, scope As UInteger, name As String, value As String)
            Dim existing = FindScopedName(workbook, name, scope)
            If value Is Nothing Then
                If existing Is Nothing Then Return
                existing.Remove()
                If Not workbook.DefinedNames.HasChildren Then workbook.DefinedNames.Remove()
            Else
                If existing Is Nothing Then
                    If workbook.DefinedNames Is Nothing Then workbook.DefinedNames = New DefinedNames()
                    existing = workbook.DefinedNames.AppendChild(New DefinedName With {.Name = name, .LocalSheetId = scope})
                End If
                existing.Text = value
            End If
            _workbookChanged = True
        End Sub

        Private Shared Function WorksheetPrintElement(Of T As {OpenXmlElement, New})(worksheet As Worksheet) As T
            Dim result = worksheet.GetFirstChild(Of T)()
            If result IsNot Nothing Then Return result
            result = New T()
            worksheet.AddChild(result)
            Return result
        End Function

        Private Shared Function ValidatePrintBreaks(breaks As IReadOnlyList(Of Integer), dimension As Integer) As Integer()
            If breaks Is Nothing Then Return Nothing
            Dim result = breaks.Distinct().OrderBy(Function(value) value).ToArray()
            If result.Any(Function(value) value <= 0 OrElse value >= dimension) Then Throw New ArgumentOutOfRangeException(NameOf(breaks))
            Return result
        End Function

        Private Shared Function ReadManualSheetBreaks(container As OpenXmlCompositeElement) As IReadOnlyList(Of Integer)
            Dim breaks = container?.Elements(Of Break)().Where(Function(item) If(item.ManualPageBreak?.Value, False)).
                Select(Function(item) CInt(item.Id.Value)).ToArray()
            Return Array.AsReadOnly(If(breaks, Array.Empty(Of Integer)()))
        End Function

        Private Shared Sub SetManualSheetBreaks(Of T As {OpenXmlCompositeElement, New})(worksheet As Worksheet, values As Integer(), otherAxisLast As Integer)
            Dim container = worksheet.GetFirstChild(Of T)()
            If container Is Nothing AndAlso values.Length = 0 Then Return
            container = WorksheetPrintElement(Of T)(worksheet)
            For Each item In container.Elements(Of Break)().Where(Function(entry) If(entry.ManualPageBreak?.Value, False)).ToArray()
                item.Remove()
            Next
            For Each value In values
                container.AppendChild(New Break With {.Id = CUInt(value), .Min = 0UI, .Max = CUInt(otherAxisLast), .ManualPageBreak = True})
            Next
            If Not container.HasChildren Then
                container.Remove()
                Return
            End If
            container.SetAttribute(New OpenXmlAttribute("count", "", container.ChildElements.Count.ToString(Globalization.CultureInfo.InvariantCulture)))
            container.SetAttribute(New OpenXmlAttribute("manualBreakCount", "", values.Length.ToString(Globalization.CultureInfo.InvariantCulture)))
        End Sub

    End Class

End Namespace
