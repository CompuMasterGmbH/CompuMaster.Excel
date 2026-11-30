Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        <Flags>
        Private Enum TableRows
            Unspecified = 0
            Data = 1
            Headers = 2
            Totals = 4
            CurrentRow = 8
            All = Data Or Headers Or Totals
        End Enum

        Private NotInheritable Class StructuredTableReference
            Friend Rows As TableRows
            Friend FirstColumn As String
            Friend LastColumn As String

            Friend Shared Function Parse(selector As String) As StructuredTableReference
                Dim result As New StructuredTableReference()
                Dim inner = selector.Substring(1, selector.Length - 2)
                If inner.StartsWith("@", StringComparison.Ordinal) Then
                    result.Rows = TableRows.CurrentRow
                    inner = inner.Substring(1)
                End If
                If inner.Length = 0 Then Return result
                If inner(0) <> "["c Then
                    result.AddSpecifier(inner)
                    Return result
                End If

                Dim offset = 0
                Do
                    Dim leaf = ReadLeaf(inner, offset)
                    offset = SkipWhitespace(inner, offset)
                    If offset < inner.Length AndAlso inner(offset) = ":"c Then
                        result.AddSpecifier(leaf)
                        offset = SkipWhitespace(inner, offset + 1)
                        result.LastColumn = UnescapeColumn(ReadLeaf(inner, offset))
                        If result.FirstColumn Is Nothing Then Throw UnsupportedSelector()
                    Else
                        result.AddSpecifier(leaf)
                    End If
                    offset = SkipWhitespace(inner, offset)
                    If offset = inner.Length Then Return result
                    If inner(offset) <> ","c Then Throw UnsupportedSelector()
                    offset = SkipWhitespace(inner, offset + 1)
                Loop
            End Function

            Private Shared Function ReadLeaf(selector As String, ByRef start As Integer) As String
                If start >= selector.Length OrElse selector(start) <> "["c Then Throw UnsupportedSelector()
                Dim finish = ReadTableSelector(selector, start)
                Dim leaf = selector.Substring(start + 1, finish - start - 2)
                start = finish
                Return leaf
            End Function

            Private Sub AddSpecifier(specifier As String)
                Dim section As TableRows
                Select Case specifier.ToUpperInvariant()
                    Case "#DATA" : section = TableRows.Data
                    Case "#HEADERS" : section = TableRows.Headers
                    Case "#TOTALS" : section = TableRows.Totals
                    Case "#THIS ROW" : section = TableRows.CurrentRow
                    Case "#ALL" : section = TableRows.All
                    Case Else
                        If specifier.Length = 0 OrElse specifier(0) = "#"c OrElse FirstColumn IsNot Nothing Then Throw UnsupportedSelector()
                        FirstColumn = UnescapeColumn(specifier)
                        Return
                End Select
                Rows = Rows Or section
                If (Rows And TableRows.CurrentRow) <> 0 AndAlso Rows <> TableRows.CurrentRow OrElse
                    Rows = (TableRows.Headers Or TableRows.Totals) Then Throw UnsupportedSelector()
            End Sub

            Private Shared Function UnescapeColumn(value As String) As String
                Return Regex.Replace(value, "'([\[\]#'@])", "$1")
            End Function

            Private Shared Function UnsupportedSelector() As NotSupportedException
                Return New NotSupportedException("The structured table reference contains unsupported selectors.")
            End Function
        End Class

        Private NotInheritable Partial Class FormulaCalculation

            Private _formulaTables As List(Of (Sheet As WorksheetSnapshot, Part As TableDefinitionPart, Data As Table))

            Friend Function EvaluateStructuredReference(name As String, reference As StructuredTableReference, sheetName As String,
                                                       formulaCell As ExcelCell, Optional workbookIndex As Integer? = Nothing) As Object
                Dim source = If(workbookIndex.HasValue, ResolveExternalWorkbook(workbookIndex.Value, allowOffline:=False), Me)
                Dim table = source.FindFormulaTable(name, sheetName, formulaCell)
                If table Is Nothing Then Return New FormulaError(If(name Is Nothing, "#REF!", "#NAME?"))
                Return TableReferenceArea(table, reference, formulaCell, workbookIndex)
            End Function

            Private Function FindFormulaTable(name As String, sheetName As String, formulaCell As ExcelCell) As StructuralTable
                If _formulaTables Is Nothing Then
                    _formulaTables = New List(Of (Sheet As WorksheetSnapshot, Part As TableDefinitionPart, Data As Table))()
                    For Each worksheet In _worksheets.Values
                        For Each part In worksheet.Part.TableDefinitionParts
                            Dim data As Table = Nothing
                            If Not _owner._changedTables.TryGetValue(part, data) Then data = part.Table
                            If data IsNot Nothing Then _formulaTables.Add((worksheet, part, data))
                        Next
                    Next
                End If

                For Each item In _formulaTables
                    If sheetName IsNot Nothing AndAlso Not String.Equals(item.Sheet.Name, sheetName, StringComparison.OrdinalIgnoreCase) Then Continue For
                    If name IsNot Nothing Then
                        If String.Equals(item.Data.Name?.Value, name, StringComparison.OrdinalIgnoreCase) OrElse
                            String.Equals(item.Data.DisplayName?.Value, name, StringComparison.OrdinalIgnoreCase) Then
                            Return New StructuralTable(item.Sheet.Part, item.Sheet.Name, item.Part, item.Data)
                        End If
                    ElseIf String.Equals(item.Sheet.Name, formulaCell.SheetName, StringComparison.OrdinalIgnoreCase) Then
                        Dim area = ReadStructuralRange(item.Data.Reference?.Value)
                        If formulaCell.RowIndex >= area.First.Row AndAlso formulaCell.RowIndex <= area.Last.Row AndAlso
                            formulaCell.ColumnIndex >= area.First.Column AndAlso formulaCell.ColumnIndex <= area.Last.Column Then
                            Return New StructuralTable(item.Sheet.Part, item.Sheet.Name, item.Part, item.Data)
                        End If
                    End If
                Next
                Return Nothing
            End Function

            Private Shared Function TableColumnMatches(column As TableColumn, name As String) As Boolean
                Dim storedName = column.Name?.Value
                Return storedName IsNot Nothing AndAlso String.Equals(DecodeText(storedName), name, StringComparison.OrdinalIgnoreCase)
            End Function

            Private Shared Function TableReferenceArea(table As StructuralTable, reference As StructuredTableReference, formulaCell As ExcelCell,
                                                        Optional workbookIndex As Integer? = Nothing) As Object
                Dim rows = If(reference.Rows = TableRows.Unspecified, TableRows.Data, reference.Rows)
                Dim firstRow = If((rows And TableRows.Headers) <> 0, table.First.Row, table.FirstDataRow)
                Dim lastRow = If((rows And TableRows.Totals) <> 0, table.Last.Row, table.LastDataRow)
                Select Case rows
                    Case TableRows.Headers
                        If table.HeaderCount = 0 Then Return New FormulaError("#REF!")
                        lastRow = table.First.Row
                    Case TableRows.Totals
                        If table.TotalsCount = 0 Then Return New FormulaError("#REF!")
                        firstRow = table.Last.Row
                    Case TableRows.CurrentRow
                        If formulaCell.RowIndex < table.FirstDataRow OrElse formulaCell.RowIndex > table.LastDataRow Then
                            Return New FormulaError("#VALUE!")
                        End If
                        firstRow = formulaCell.RowIndex
                        lastRow = firstRow
                End Select
                If firstRow > lastRow Then Return New FormulaError("#REF!")

                Dim firstColumn = table.First.Column
                Dim lastColumn = table.Last.Column
                If reference.FirstColumn IsNot Nothing Then
                    Dim columns = table.Source.TableColumns?.Elements(Of TableColumn)().ToList()
                    If columns Is Nothing Then Return New FormulaError("#REF!")
                    Dim first = columns.FindIndex(Function(column) TableColumnMatches(column, reference.FirstColumn))
                    Dim last = If(reference.LastColumn Is Nothing, first,
                        columns.FindIndex(Function(column) TableColumnMatches(column, reference.LastColumn)))
                    If first < 0 OrElse last < 0 OrElse Math.Max(first, last) > table.Last.Column - table.First.Column Then
                        Return New FormulaError("#REF!")
                    End If
                    firstColumn += first
                    lastColumn = table.First.Column + last
                End If

                Return New FormulaArea(table.SheetName, New ExcelCell(Nothing, firstRow, firstColumn, ExcelCell.ValueTypes.All),
                                       New ExcelCell(Nothing, lastRow, lastColumn, ExcelCell.ValueTypes.All), workbookIndex)
            End Function

        End Class

    End Class

End Namespace
