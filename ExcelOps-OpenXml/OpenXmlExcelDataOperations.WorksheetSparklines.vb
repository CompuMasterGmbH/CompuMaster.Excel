Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet
Imports X14 = DocumentFormat.OpenXml.Office2010.Excel
Imports OfficeExcel = DocumentFormat.OpenXml.Office.Excel
Imports Color = System.Drawing.Color

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const SparklineExtensionUri As String = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"
        Private Const SparklineRevisionNamespace As String = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"

        ''' <summary>Lists the saved cells, sources and types of worksheet sparklines.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>In-cell charts in package order. GroupIndex is zero-based.</returns>
        Public Function GetWorksheetSparklines(sheetName As String) As IReadOnlyList(Of (Cell As ExcelCell, SourceFormula As String, Kind As ExcelSparklineKind, GroupIndex As Integer))
            Using LockWorkbookOperation()
                Dim sheet = GetWorksheetPart(sheetName).Worksheet
                Return Array.AsReadOnly(sheet.Descendants(Of X14.SparklineGroup)().SelectMany(
                    Function(group, index)
                        Dim kind = If(group.Type?.Value, X14.SparklineTypeValues.Line)
                        Dim chartType = If(kind = X14.SparklineTypeValues.Column, ExcelSparklineKind.Column,
                                           If(kind = X14.SparklineTypeValues.Stacked, ExcelSparklineKind.WinLoss, ExcelSparklineKind.Line))
                        Return group.Sparklines.Elements(Of X14.Sparkline)().
                            Select(Function(item) (New ExcelCell(sheetName, item.ReferenceSequence.Text, ExcelCell.ValueTypes.All), item.Formula.Text, chartType, index))
                    End Function).ToArray())
            End Using
        End Function

        ''' <summary>Creates a group of in-cell charts from local workbook data.</summary>
        ''' <param name="source">Rectangle containing the source series.</param>
        ''' <param name="destination">A row or column containing a cell for each source series.</param>
        ''' <param name="kind">Sparkline type.</param>
        ''' <param name="seriesColor">Optional series color. Excel renders the stored color.</param>
        ''' <param name="showMarkers">Whether line sparklines show point markers.</param>
        ''' <remarks>Use one source row per destination row, or one source column per destination column.
        ''' A single destination cell accepts one source row or column. Existing groups need to be removed before reusing a cell.</remarks>
        Public Sub AddWorksheetSparklines(source As ExcelRange, destination As ExcelRange, kind As ExcelSparklineKind,
                                          Optional seriesColor As Color? = Nothing, Optional showMarkers As Boolean = False)
            ValidateFormattingRange(source)
            ValidateFormattingRange(destination)
            If Not [Enum].IsDefined(GetType(ExcelSparklineKind), kind) Then Throw New ArgumentOutOfRangeException(NameOf(kind))
            If showMarkers AndAlso kind <> ExcelSparklineKind.Line Then Throw New ArgumentException("Point markers require line sparklines.", NameOf(showMarkers))
            Dim from = source.AddressStart
            Dim through = source.AddressEnd
            Dim first = destination.AddressStart
            Dim last = destination.AddressEnd
            Dim rows = last.RowIndex - first.RowIndex
            Dim columns = last.ColumnIndex - first.ColumnIndex
            Dim sourceRows = through.RowIndex - from.RowIndex
            Dim sourceColumns = through.ColumnIndex - from.ColumnIndex
            If rows > 0 AndAlso columns > 0 Then Throw New ArgumentException("Expected a single destination row or column.", NameOf(destination))
            Dim byRow = columns = 0 AndAlso rows = sourceRows
            If Not byRow AndAlso (rows > 0 OrElse columns <> sourceColumns) Then
                Throw New ArgumentException("Expected a source series for each destination cell.", NameOf(source))
            End If
            If String.Equals(destination.SheetName, source.SheetName, StringComparison.OrdinalIgnoreCase) AndAlso IntersectsRange(destination, source) Then
                Throw New ArgumentException("A sparkline source must stay outside the destination.", NameOf(source))
            End If
            Using LockWorkbookOperation()
                GetWorksheetPart(source.SheetName)
                Dim part = GetWorksheetPart(destination.SheetName)
                Dim sheet = part.Worksheet
                If If(sheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) OrElse
                   MergedCells(destination.SheetName).Any(Function(item) IntersectsRange(destination, item)) Then
                    Throw UnsupportedOperation("Adding sparklines to a protected worksheet or merged destinations")
                End If
                If sheet.Descendants(Of X14.Sparkline)().Any(Function(item)
                    Dim cell As New ExcelCell(destination.SheetName, item.ReferenceSequence.Text, ExcelCell.ValueTypes.All)
                    Return CellIsInRange(cell.RowIndex, cell.ColumnIndex, destination)
                End Function) Then Throw UnsupportedOperation("Adding sparklines over an existing group")

                Dim items As New List(Of X14.Sparkline)
                For index = 0 To System.Math.Max(rows, columns)
                    Dim top = from.RowIndex + If(byRow, index, 0)
                    Dim bottom = If(byRow, top, through.RowIndex)
                    Dim left = from.ColumnIndex + If(byRow, 0, index)
                    Dim right = If(byRow, through.ColumnIndex, left)
                    Dim series = CellRectangle(source.SheetName, top, left, bottom, right)
                    Dim target = ExcelCell.LocalCellAddress(first.RowIndex + If(byRow, index, 0), first.ColumnIndex + If(byRow, 0, index))
                    items.Add(New X14.Sparkline(New OfficeExcel.Formula(FormatSheetName(source.SheetName) & WorksheetRuleAddress(series)),
                                                 New OfficeExcel.ReferenceSequence(target)))
                Next
                Dim types = {X14.SparklineTypeValues.Line, X14.SparklineTypeValues.Column, X14.SparklineTypeValues.Stacked}
                Dim group As New X14.SparklineGroup With {
                    .Type = types(CInt(kind)), .DisplayEmptyCellsAs = New X14.DisplayBlanksAsValues("gap"), .Markers = showMarkers,
                    .SeriesColor = New X14.SeriesColor With {.Rgb = New HexBinaryValue(If(seriesColor, Color.FromArgb(55, 96, 146)).ToArgb().ToString("X8"))},
                    .NegativeColor = New X14.NegativeColor With {.Rgb = New HexBinaryValue("FFD00000")},
                    .AxisColor = New X14.AxisColor With {.Rgb = New HexBinaryValue("FF000000")},
                    .MarkersColor = New X14.MarkersColor With {.Rgb = New HexBinaryValue("FFD00000")},
                    .Sparklines = New X14.Sparklines(items)
                }
                group.AddNamespaceDeclaration("xr2", SparklineRevisionNamespace)
                group.MCAttributes = New MarkupCompatibilityAttributes With {.Ignorable = "xr2"}
                group.SetAttribute(New OpenXmlAttribute("xr2", "uid", SparklineRevisionNamespace, Guid.NewGuid().ToString("B").ToUpperInvariant()))
                Dim groups = sheet.Descendants(Of X14.SparklineGroups)().SingleOrDefault()
                If groups Is Nothing Then
                    Dim extensions = sheet.GetFirstChild(Of WorksheetExtensionList)()
                    If extensions Is Nothing Then extensions = sheet.AppendChild(New WorksheetExtensionList())
                    groups = New X14.SparklineGroups()
                    extensions.AppendChild(New WorksheetExtension(groups) With {.Uri = SparklineExtensionUri})
                End If
                groups.AppendChild(group)
                _changedSheets.Add(part)
            End Using
        End Sub

        ''' <summary>Removes the sparkline group that contains a specified worksheet cell.</summary>
        ''' <param name="cell">Cell containing any sparkline in the group.</param>
        ''' <returns>True when a group was found and removed.</returns>
        Public Function RemoveWorksheetSparklineGroup(cell As ExcelCell) As Boolean
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(cell.SheetName)
                Dim sheet = part.Worksheet
                If If(sheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Removing sparklines from a protected worksheet")
                Dim group = sheet.Descendants(Of X14.SparklineGroup)().FirstOrDefault(
                    Function(item) item.Sparklines.Elements(Of X14.Sparkline)().
                        Any(Function(spark) String.Equals(spark.ReferenceSequence?.Text, cell.Address, StringComparison.OrdinalIgnoreCase)))
                If group Is Nothing Then Return False
                Dim container = group.Parent
                group.Remove()
                If Not container.HasChildren Then
                    Dim extension = container.Parent
                    container.Remove()
                    If Not extension.HasChildren Then
                        Dim extensions = extension.Parent
                        extension.Remove()
                        If Not extensions.HasChildren Then extensions.Remove()
                    End If
                End If
                _changedSheets.Add(part)
                Return True
            End Using
        End Function

    End Class

End Namespace
