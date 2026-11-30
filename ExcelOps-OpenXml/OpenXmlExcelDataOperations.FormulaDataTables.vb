Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Partial Class FormulaCalculation

            Private ReadOnly Property UsesSavedDataTableResults As Boolean
                Get
                    Return _run.AutomaticAfterEdit AndAlso
                        If(_owner.WorkbookPart.Workbook.CalculationProperties?.CalculationMode?.Value, CalculateModeValues.Auto) = CalculateModeValues.AutoNoTable
                End Get
            End Property

            Private Function EvaluateDataTable(worksheet As WorksheetSnapshot, group As SpillArea, formula As CellFormula) As Object
                If _run.DataTableInputs IsNot Nothing Then Throw New NotSupportedException("A data table cannot use another data table in its model.")
                Dim twoInputs = If(formula.DataTable2D?.Value, False)
                Dim rowInput = twoInputs OrElse If(formula.DataTableRow?.Value, False)
                Dim firstInput As (Row As Integer, Column As Integer)
                Dim secondInput As (Row As Integer, Column As Integer)
                If group.First.Row = 0 OrElse group.First.Column = 0 OrElse If(formula.Input1Deleted?.Value, False) OrElse
                    String.IsNullOrEmpty(formula.R1?.Value) OrElse Not TryA1Coordinates(formula.R1.Value, firstInput) OrElse
                    group.Contains(firstInput.Row, firstInput.Column) Then Return New FormulaError("#REF!")
                If twoInputs AndAlso (If(formula.Input2Deleted?.Value, False) OrElse String.IsNullOrEmpty(formula.R2?.Value) OrElse
                    Not TryA1Coordinates(formula.R2.Value, secondInput) OrElse firstInput.Equals(secondInput) OrElse
                    group.Contains(secondInput.Row, secondInput.Column)) Then Return New FormulaError("#REF!")

                Dim values = AllocateMatrixValues(group.Height, group.Width)
                Dim rowHeaders As Object() = Nothing
                Dim columnHeaders As Object() = Nothing
                If rowInput Then
                    rowHeaders = Enumerable.Range(group.First.Column, group.Width).
                        Select(Function(column) ReadCell(worksheet.Name, group.First.Row - 1, column)).ToArray()
                End If
                If twoInputs OrElse Not rowInput Then
                    columnHeaders = Enumerable.Range(group.First.Row, group.Height).
                        Select(Function(row) ReadCell(worksheet.Name, row, group.First.Column - 1)).ToArray()
                End If

                Dim firstLocation As New FormulaLocation(_owner, worksheet.Name, firstInput.Row, firstInput.Column)
                Dim secondLocation As New FormulaLocation(_owner, worksheet.Name, secondInput.Row, secondInput.Column)
                Dim substitutions As New Dictionary(Of FormulaLocation, Object)(If(twoInputs, 2, 1))
                For row = 0 To group.Height - 1
                    For column = 0 To group.Width - 1
                        substitutions(firstLocation) = If(rowInput, rowHeaders(column), columnHeaders(row))
                        If twoInputs Then substitutions(secondLocation) = columnHeaders(row)
                        ' The model must use a separate result cache for every substitution.
                        Dim scenario As New CalculationRun(_run, substitutions)
                        Dim calculation As New FormulaCalculation(_owner, scenario, Me)
                        Dim modelRow = If(twoInputs OrElse Not rowInput, group.First.Row - 1, group.First.Row + row)
                        Dim modelColumn = If(rowInput, group.First.Column - 1, group.First.Column + column)
                        Dim output = calculation.ReadCell(worksheet.Name, modelRow, modelColumn)
                        If scenario.IterationWorkbook IsNot Nothing Then
                            Throw New NotSupportedException("A data table model cannot use iterative circular calculation.")
                        End If
                        values(row * group.Width + column) = output
                    Next
                Next
                Return New FormulaMatrix(group.Height, group.Width, values)
            End Function

        End Class

    End Class

End Namespace
