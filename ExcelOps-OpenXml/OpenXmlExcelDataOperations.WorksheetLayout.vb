Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the stored width of a worksheet column or the worksheet's default width.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        ''' <returns>The width in Excel character units, or null when the workbook leaves the width to Excel.</returns>
        Public Function GetColumnWidth(sheetName As String, columnIndex As Integer) As Double?
            ValidateCoordinates(0, columnIndex)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName).Worksheet
                Dim index = CUInt(columnIndex + 1)
                Dim column = worksheet.Elements(Of Columns)().SelectMany(Function(group) group.Elements(Of Column)()).
                    FirstOrDefault(Function(item) item.Min.Value <= index AndAlso index <= item.Max.Value)
                Return If(column?.Width?.Value, worksheet.SheetFormatProperties?.DefaultColumnWidth?.Value)
            End Using
        End Function

        ''' <summary>Reads the stored height of a worksheet row or the worksheet's default height.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <returns>The height in points, or null when the workbook leaves the height to Excel.</returns>
        Public Function GetRowHeight(sheetName As String, rowIndex As Integer) As Double?
            ValidateCoordinates(rowIndex, 0)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Return If(FindRow(GetSheetData(part), rowIndex, False)?.Height?.Value,
                          part.Worksheet.SheetFormatProperties?.DefaultRowHeight?.Value)
            End Using
        End Function

        ''' <summary>Reads the stored color of a worksheet tab.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The stored color reference, or null for Excel's default tab color.</returns>
        Public Function GetWorksheetTabColor(sheetName As String) As ExcelStyleColor
            Using LockWorkbookOperation()
                Return ReadStyleColor(GetWorksheetPart(sheetName).Worksheet.SheetProperties?.TabColor)
            End Using
        End Function

        ''' <summary>Changes the color of a worksheet tab.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="color">An RGB or workbook design color. Null restores Excel's default tab color.</param>
        Public Sub SetWorksheetTabColor(sheetName As String, color As ExcelStyleColor)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim properties = part.Worksheet.SheetProperties
                If properties Is Nothing Then
                    If color Is Nothing Then Return
                    properties = New SheetProperties()
                    part.Worksheet.AddChild(properties)
                End If
                properties.TabColor = If(color Is Nothing, Nothing, WriteStyleColor(New TabColor(), color))
                _changedSheets.Add(part)
            End Using
        End Sub

        ''' <summary>Reads the display zoom of the first workbook view.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The zoom percentage, with 100 as the default.</returns>
        Public Function GetWorksheetZoom(sheetName As String) As Integer
            Return GetWorksheetZoom(sheetName, 0)
        End Function

        ''' <inheritdoc cref="GetWorksheetZoom(String)"/>
        ''' <param name="workbookViewIndex">Zero-based index of the saved workbook window.</param>
        Public Function GetWorksheetZoom(sheetName As String, workbookViewIndex As Integer) As Integer
            Using LockWorkbookOperation()
                RequireWorkbookWindow(workbookViewIndex, createDefault:=False)
                Return CInt(If(GetWorksheetView(GetWorksheetPart(sheetName), CUInt(workbookViewIndex), False)?.ZoomScale?.Value, 100UI))
            End Using
        End Function

        ''' <summary>Sets the display zoom of the first workbook view.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="percentage">Zoom from 10 through 400 percent.</param>
        Public Sub SetWorksheetZoom(sheetName As String, percentage As Integer)
            SetWorksheetZoom(sheetName, percentage, 0)
        End Sub

        ''' <inheritdoc cref="SetWorksheetZoom(String, Integer)"/>
        ''' <param name="workbookViewIndex">Zero-based index of the saved workbook window.</param>
        Public Sub SetWorksheetZoom(sheetName As String, percentage As Integer, workbookViewIndex As Integer)
            If percentage < 10 OrElse percentage > 400 Then Throw New ArgumentOutOfRangeException(NameOf(percentage))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                RequireWorkbookWindow(workbookViewIndex, createDefault:=True)
                GetWorksheetView(part, CUInt(workbookViewIndex), True).ZoomScale = CUInt(percentage)
                _changedSheets.Add(part)
            End Using
        End Sub

        ''' <summary>Reads the frozen row and column counts of the first workbook view.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The counts of frozen rows and columns. A split without freezing yields zero counts.</returns>
        Public Function GetFrozenPanes(sheetName As String) As (Rows As Integer, Columns As Integer)
            Using LockWorkbookOperation()
                Dim pane = GetWorksheetView(GetWorksheetPart(sheetName), 0UI, False)?.GetFirstChild(Of Pane)()
                Dim state = pane?.State?.Value
                If state <> PaneStateValues.Frozen AndAlso state <> PaneStateValues.FrozenSplit Then Return (0, 0)
                Return (CInt(If(pane?.VerticalSplit?.Value, 0)), CInt(If(pane?.HorizontalSplit?.Value, 0)))
            End Using
        End Function

        ''' <summary>Freezes rows and columns in the first workbook view.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rows">The number of rows to freeze from the top.</param>
        ''' <param name="columns">The number of columns to freeze from the left.</param>
        ''' <remarks>Pass zero for both counts to remove the existing pane split.</remarks>
        Public Sub SetFrozenPanes(sheetName As String, rows As Integer, columns As Integer)
            ValidateCoordinates(rows, columns)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                GetOrCreateFirstWorkbookView()
                Dim view = GetWorksheetView(part, 0UI, True)
                Dim original = view.GetFirstChild(Of Pane)()
                Dim selectedPane = If(original?.ActivePane?.Value, PaneValues.TopLeft)
                Dim selection = view.Elements(Of Selection)().FirstOrDefault(
                    Function(item) If(item.Pane?.Value, PaneValues.TopLeft) = selectedPane)
                Dim activeCell = If(selection?.ActiveCell?.Value, ExcelCell.LocalCellAddress(rows, columns))
                Dim cell As New ExcelCell(sheetName, activeCell, ExcelCell.ValueTypes.All)
                original?.Remove()
                view.RemoveAllChildren(Of Selection)()
                If rows > 0 OrElse columns > 0 Then
                    Dim pane As New Pane With {
                        .State = PaneStateValues.Frozen,
                        .TopLeftCell = ExcelCell.LocalCellAddress(rows, columns),
                        .ActivePane = If(rows > 0, If(columns > 0, PaneValues.BottomRight, PaneValues.BottomLeft), PaneValues.TopRight)
                    }
                    If rows > 0 Then pane.VerticalSplit = CDbl(rows)
                    If columns > 0 Then pane.HorizontalSplit = CDbl(columns)
                    view.AddChild(pane)
                End If
                SelectCell(cell)
                _changedSheets.Add(part)
            End Using
        End Sub

        ''' <summary>Reads the positions and scroll origin of an unfrozen split in the first workbook view.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Divider positions in points and the scrollable pane's first cell, or zero positions for a view without an unfrozen split.</returns>
        Public Function GetSplitPanes(sheetName As String) As (HorizontalPoints As Double, VerticalPoints As Double, TopLeftCell As String)
            Using LockWorkbookOperation()
                Dim pane = GetWorksheetView(GetWorksheetPart(sheetName), 0UI, False)?.GetFirstChild(Of Pane)()
                If pane Is Nothing OrElse If(pane.State?.Value, PaneStateValues.Split) <> PaneStateValues.Split Then Return (0, 0, Nothing)
                Return (If(pane.HorizontalSplit?.Value, 0) / 20, If(pane.VerticalSplit?.Value, 0) / 20, pane.TopLeftCell?.Value)
            End Using
        End Function

        ''' <summary>Splits the first workbook view into independently scrollable panes.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="horizontalPoints">Distance of the vertical divider from the left in points. Zero omits that divider.</param>
        ''' <param name="verticalPoints">Distance of the horizontal divider from the top in points. Zero omits that divider.</param>
        ''' <param name="topLeftCell">Optional unqualified A1 address of the scrollable pane's first cell.</param>
        ''' <remarks>Two zero distances remove any existing split or freeze. The position is stored in twentieths of a point.</remarks>
        Public Sub SetSplitPanes(sheetName As String, horizontalPoints As Double, verticalPoints As Double, Optional topLeftCell As String = Nothing)
            Dim horizontal = ValidateSplitDistance(horizontalPoints, NameOf(horizontalPoints))
            Dim vertical = ValidateSplitDistance(verticalPoints, NameOf(verticalPoints))
            If horizontal = 0 AndAlso vertical = 0 Then
                SetFrozenPanes(sheetName, 0, 0)
                Return
            End If
            Dim scrollOrigin = If(topLeftCell Is Nothing, Nothing, New ExcelCell(sheetName, topLeftCell, ExcelCell.ValueTypes.All))
            If scrollOrigin IsNot Nothing Then ValidateCoordinates(scrollOrigin.RowIndex, scrollOrigin.ColumnIndex)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                GetOrCreateFirstWorkbookView()
                Dim view = GetWorksheetView(part, 0UI, True)
                Dim original = view.GetFirstChild(Of Pane)()
                Dim activePane = If(original?.ActivePane?.Value, PaneValues.TopLeft)
                Dim oldSelection = view.Elements(Of Selection)().FirstOrDefault(
                    Function(selection) If(selection.Pane?.Value, PaneValues.TopLeft) = activePane)
                Dim address = If(oldSelection?.ActiveCell?.Value, If(scrollOrigin?.Address, "A1"))
                Dim pane As New Pane With {
                    .State = PaneStateValues.Split, .TopLeftCell = scrollOrigin?.Address,
                    .ActivePane = If(vertical > 0, If(horizontal > 0, PaneValues.BottomRight, PaneValues.BottomLeft), PaneValues.TopRight)
                }
                If horizontal > 0 Then pane.HorizontalSplit = horizontal
                If vertical > 0 Then pane.VerticalSplit = vertical
                original?.Remove()
                view.RemoveAllChildren(Of Selection)()
                view.AddChild(pane)
                view.AddChild(New Selection With {
                    .Pane = pane.ActivePane.Value, .ActiveCell = address, .SequenceOfReferences = New ListValue(Of StringValue) With {.InnerText = address}
                })
                _changedSheets.Add(part)
            End Using
        End Sub

        Private Shared Function ValidateSplitDistance(points As Double, parameter As String) As Double
            If Double.IsNaN(points) OrElse Double.IsInfinity(points) OrElse points < 0 OrElse points > Integer.MaxValue / 20.0 Then
                Throw New ArgumentOutOfRangeException(parameter)
            End If
            Return System.Math.Round(points * 20, MidpointRounding.AwayFromZero)
        End Function

        ''' <summary>Reads whether the first workbook view shows gridlines.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>True when gridlines are displayed.</returns>
        Public Function GetWorksheetGridlines(sheetName As String) As Boolean
            Using LockWorkbookOperation()
                Return If(GetWorksheetView(GetWorksheetPart(sheetName), 0UI, False)?.ShowGridLines?.Value, True)
            End Using
        End Function

        ''' <summary>Changes gridline visibility in the first workbook view.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="show">Whether to display gridlines.</param>
        Public Sub SetWorksheetGridlines(sheetName As String, show As Boolean)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                GetOrCreateFirstWorkbookView()
                GetWorksheetView(part, 0UI, True).ShowGridLines = show
                _changedSheets.Add(part)
            End Using
        End Sub

        ''' <summary>Reads row outline information.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <returns>The outline level and stored hidden flag.</returns>
        Public Function GetRowOutline(sheetName As String, rowIndex As Integer) As (Level As Integer, Hidden As Boolean)
            ValidateCoordinates(rowIndex, 0)
            Using LockWorkbookOperation()
                Dim row = FindRow(GetSheetData(GetWorksheetPart(sheetName)), rowIndex, False)
                Return (CInt(If(row?.OutlineLevel?.Value, CByte(0))), If(row?.Hidden?.Value, False))
            End Using
        End Function

        ''' <summary>Reads column outline information.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        ''' <returns>The outline level and stored hidden flag.</returns>
        Public Function GetColumnOutline(sheetName As String, columnIndex As Integer) As (Level As Integer, Hidden As Boolean)
            ValidateCoordinates(0, columnIndex)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName).Worksheet
                Dim index = CUInt(columnIndex + 1)
                Dim column = worksheet.Elements(Of Columns)().SelectMany(Function(group) group.Elements(Of Column)()).
                    FirstOrDefault(Function(item) item.Min.Value <= index AndAlso index <= item.Max.Value)
                Return (CInt(If(column?.OutlineLevel?.Value, CByte(0))), If(column?.Hidden?.Value, False))
            End Using
        End Function

        ''' <summary>Sets the outline level of a consecutive group of rows.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="firstRow">First zero-based row index.</param>
        ''' <param name="lastRow">Last zero-based row index, inclusive.</param>
        ''' <param name="level">Outline level from 0 through 7.</param>
        ''' <param name="hidden">New visibility, or null to retain the current visibility of each row.</param>
        Public Sub SetRowOutline(sheetName As String, firstRow As Integer, lastRow As Integer, level As Integer, Optional hidden As Boolean? = Nothing)
            ValidateCoordinates(firstRow, 0)
            ValidateCoordinates(lastRow, 0)
            ValidateOutline(firstRow, lastRow, level)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim data = GetSheetData(part)
                For rowIndex = firstRow To lastRow
                    Dim row = FindRow(data, rowIndex, True)
                    row.OutlineLevel = If(level = 0, Nothing, New ByteValue(CByte(level)))
                    If hidden.HasValue Then row.Hidden = hidden.Value
                Next
                Dim format = EnsureOutlineSheetFormat(part.Worksheet)
                format.OutlineLevelRow = data.Elements(Of Row)().Select(Function(row) If(row.OutlineLevel?.Value, CByte(0))).DefaultIfEmpty().Max()
                _changedSheets.Add(part)
                If hidden.HasValue Then
                    ResetCalculationDependencies()
                    RecalculationRequired = True
                End If
            End Using
        End Sub

        ''' <summary>Sets the outline level of a consecutive group of columns.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="firstColumn">First zero-based column index.</param>
        ''' <param name="lastColumn">Last zero-based column index, inclusive.</param>
        ''' <param name="level">Outline level from 0 through 7.</param>
        ''' <param name="hidden">New visibility, or null to retain the current visibility of each column.</param>
        Public Sub SetColumnOutline(sheetName As String, firstColumn As Integer, lastColumn As Integer, level As Integer, Optional hidden As Boolean? = Nothing)
            ValidateCoordinates(0, firstColumn)
            ValidateCoordinates(0, lastColumn)
            ValidateOutline(firstColumn, lastColumn, level)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim worksheet = part.Worksheet
                Dim groups = worksheet.Elements(Of Columns)().ToArray()
                If groups.Length > 1 Then Throw UnsupportedOperation("Changing outline levels in worksheets with multiple column layout groups")
                Dim previous = groups.SingleOrDefault()
                Dim layouts = ReadColumnLayouts(previous)
                For columnIndex = firstColumn To lastColumn
                    Dim column = If(DirectCast(layouts(columnIndex)?.CloneNode(False), Column), New Column())
                    column.OutlineLevel = If(level = 0, Nothing, New ByteValue(CByte(level)))
                    If hidden.HasValue Then column.Hidden = hidden.Value
                    layouts(columnIndex) = column
                Next
                Dim replacement = BuildColumnLayouts(previous, layouts)
                If previous Is Nothing Then
                    worksheet.AddChild(replacement)
                Else
                    worksheet.ReplaceChild(replacement, previous)
                End If
                EnsureOutlineSheetFormat(worksheet).OutlineLevelColumn =
                    replacement.Elements(Of Column)().Select(Function(column) If(column.OutlineLevel?.Value, CByte(0))).DefaultIfEmpty().Max()
                _changedSheets.Add(part)
            End Using
        End Sub

        Private Shared Sub ValidateOutline(first As Integer, last As Integer, level As Integer)
            If first > last Then Throw New ArgumentException("Expected an ascending outline range.")
            If level < 0 OrElse level > 7 Then Throw New ArgumentOutOfRangeException(NameOf(level))
        End Sub

        Private Shared Function EnsureOutlineSheetFormat(worksheet As Worksheet) As SheetFormatProperties
            If worksheet.SheetFormatProperties Is Nothing Then worksheet.AddChild(New SheetFormatProperties With {.DefaultRowHeight = 15})
            Return worksheet.SheetFormatProperties
        End Function

    End Class

End Namespace
