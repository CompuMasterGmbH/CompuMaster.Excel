Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly ConsolidationFunctions As String() = {
            "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV", "STDEVP", "SUM", "VAR", "VARP"
        }

        ''' <summary>Consolidates aligned cell positions from same-sized ranges in the workbook.</summary>
        ''' <param name="sources">Source rectangles of the same size, in workbook coordinates.</param>
        ''' <param name="destination">Upper-left cell of the consolidation output.</param>
        ''' <param name="aggregation">Aggregation applied at each position.</param>
        ''' <param name="linkToSources">Whether to write formulas referencing the source cells. Otherwise writes evaluated results.</param>
        ''' <remarks>Static results use the calculation engine and read all sources before writing.
        ''' Linked consolidation requires a destination outside all source rectangles. The operation retains destination styles.</remarks>
        Public Sub ConsolidateRangesByPosition(sources As IReadOnlyList(Of ExcelRange), destination As ExcelCell,
                                               aggregation As ExcelSubtotalFunction, Optional linkToSources As Boolean = False)
            If sources Is Nothing Then Throw New ArgumentNullException(NameOf(sources))
            Dim areas = sources.ToArray()
            If areas.Length = 0 OrElse areas.Length > 255 Then Throw New ArgumentException("Expected 1 to 255 source ranges.", NameOf(sources))
            If Not [Enum].IsDefined(GetType(ExcelSubtotalFunction), aggregation) Then Throw New ArgumentOutOfRangeException(NameOf(aggregation))
            ValidateAddress(destination)
            For Each source In areas
                ValidateFormattingRange(source)
            Next
            Dim first = areas(0).AddressStart
            Dim last = areas(0).AddressEnd
            Dim height = last.RowIndex - first.RowIndex
            Dim width = last.ColumnIndex - first.ColumnIndex
            If areas.Any(Function(area) area.AddressEnd.RowIndex - area.AddressStart.RowIndex <> height OrElse
                         area.AddressEnd.ColumnIndex - area.AddressStart.ColumnIndex <> width) Then
                Throw New ArgumentException("The source ranges must have the same size.", NameOf(sources))
            End If
            ValidateCoordinates(destination.RowIndex + height, destination.ColumnIndex + width)
            Dim output = CellRectangle(destination.SheetName, destination.RowIndex, destination.ColumnIndex,
                                       destination.RowIndex + height, destination.ColumnIndex + width)
            If linkToSources AndAlso areas.Any(Function(area) String.Equals(area.SheetName, destination.SheetName, StringComparison.OrdinalIgnoreCase) AndAlso
                                                   IntersectsRange(output, area)) Then
                Throw New ArgumentException("A linked consolidation must not overlap a source range.", NameOf(destination))
            End If

            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(destination.SheetName)
                If If(part.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) OrElse
                   MergedCells(destination.SheetName).Any(Function(item) IntersectsRange(output, item)) OrElse
                   part.PivotTableParts.Any(Function(pivot)
                       Dim reference = pivot.PivotTableDefinition?.Location?.Reference?.Value
                       Return reference IsNot Nothing AndAlso IntersectsRange(output, New ExcelRange(destination.SheetName, reference))
                   End Function) Then Throw UnsupportedOperation("Consolidating into a protected sheet, merged cells, or a PivotTable report")
                For Each area In areas
                    GetWorksheetPart(area.SheetName)
                Next
                If Not linkToSources Then EnsureCalculationEnabled()
                Dim functionName = ConsolidationFunctions(CInt(aggregation) - 1)
                Dim calculation = If(linkToSources, Nothing, New FormulaCalculation(Me))
                Dim pending As New List(Of (Row As Integer, Column As Integer, Payload As Cell))
                For rowOffset = 0 To height
                    For columnOffset = 0 To width
                        Dim row = destination.RowIndex + rowOffset
                        Dim column = destination.ColumnIndex + columnOffset
                        Dim existing = GetCell(destination.SheetName, row, column)
                        If IsGroupedFormulaCell(part, destination.SheetName, row, column, existing?.CellFormula) Then
                            Throw UnsupportedOperation("Consolidating over a grouped formula")
                        End If
                        Dim expression = ConsolidationExpression(areas, functionName, rowOffset, columnOffset)
                        If expression.Length > 8191 Then Throw UnsupportedOperation("Consolidating a formula beyond Excel's formula length limit")
                        Dim payload As Cell
                        If linkToSources Then
                            payload = New Cell With {.CellFormula = New CellFormula(expression)}
                        Else
                            Dim target As New ExcelCell(destination.SheetName, row, column, ExcelCell.ValueTypes.All)
                            payload = CreateCellPayload(calculation.EvaluateExpression(FormulaParser.Parse(expression), target))
                        End If
                        pending.Add((row, column, payload))
                    Next
                Next
                For Each item In pending
                    EditCell(destination.SheetName, item.Row, item.Column, item.Payload, calculateOnEdit:=False)
                Next
                If _pendingCellEdits.Count > 0 Then
                    Dim recalculate As New FormulaCalculation(Me)
                    recalculate.RecalculateAfterEdit()
                End If
            End Using
        End Sub

        Private Shared Function ConsolidationExpression(areas As ExcelRange(), functionName As String, rowOffset As Integer,
                                                        columnOffset As Integer) As String
            Dim references = areas.Select(
                Function(area)
                    Dim start = area.AddressStart
                    Dim cell As New ExcelCell(start.SheetName, start.RowIndex + rowOffset, start.ColumnIndex + columnOffset, ExcelCell.ValueTypes.All)
                    Return FormatSheetName(start.SheetName) & AbsoluteCellAddress(cell)
                End Function)
            Return functionName & "(" & String.Join(",", references) & ")"
        End Function

    End Class

End Namespace
