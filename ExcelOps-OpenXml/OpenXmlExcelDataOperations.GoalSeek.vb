Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Finds one changing-cell value that makes a worksheet formula approach a target.</summary>
        ''' <param name="formulaCell">Scalar worksheet formula to evaluate.</param>
        ''' <param name="changingCell">Single workbook cell to substitute during each evaluation.</param>
        ''' <param name="targetValue">Desired numerical formula result.</param>
        ''' <param name="lowerBound">Finite lower bound for the changing cell.</param>
        ''' <param name="upperBound">Finite upper bound greater than the lower bound.</param>
        ''' <param name="solution">Receives the candidate that meets the tolerance, or NaN when no candidate is found.</param>
        ''' <param name="resultTolerance">Maximum absolute difference from the target result.</param>
        ''' <param name="maxIterations">Maximum number of midpoint evaluations.</param>
        ''' <returns>True when a candidate meets the result tolerance.</returns>
        ''' <remarks>Uses bisection. The formula should be continuous and bracket the target between the two supplied bounds.
        ''' Evaluates temporary substitutions without writing changing cells or formula results.</remarks>
        Public Function TryFindGoalSeekInput(formulaCell As ExcelCell, changingCell As ExcelCell, targetValue As Double, lowerBound As Double,
                                             upperBound As Double, ByRef solution As Double, Optional resultTolerance As Double = 0.000000001,
                                             Optional maxIterations As Integer = 100) As Boolean
            ValidateAddress(formulaCell)
            ValidateAddress(changingCell)
            ValidateCoordinates(formulaCell.RowIndex, formulaCell.ColumnIndex)
            ValidateCoordinates(changingCell.RowIndex, changingCell.ColumnIndex)
            If Not GoalSeekFinite(targetValue) Then Throw New ArgumentOutOfRangeException(NameOf(targetValue))
            If Not GoalSeekFinite(lowerBound) Then Throw New ArgumentOutOfRangeException(NameOf(lowerBound))
            If Not GoalSeekFinite(upperBound) OrElse upperBound <= lowerBound Then Throw New ArgumentOutOfRangeException(NameOf(upperBound))
            If Not GoalSeekFinite(resultTolerance) OrElse resultTolerance <= 0.0 Then Throw New ArgumentOutOfRangeException(NameOf(resultTolerance))
            If maxIterations < 1 Then Throw New ArgumentOutOfRangeException(NameOf(maxIterations))
            solution = Double.NaN
            Using LockWorkbookOperation()
                EnsureCalculationEnabled()
                Dim modelPart = GetWorksheetPart(formulaCell.SheetName)
                Dim model = GetCell(formulaCell.SheetName, formulaCell.RowIndex, formulaCell.ColumnIndex)
                Dim inputPart = GetWorksheetPart(changingCell.SheetName)
                Dim candidateCell = GetCell(changingCell.SheetName, changingCell.RowIndex, changingCell.ColumnIndex)
                If model?.CellFormula Is Nothing Then Throw New ArgumentException("Expected a target formula.", NameOf(formulaCell))
                If IsGroupedFormulaCell(modelPart, formulaCell.SheetName, formulaCell.RowIndex, formulaCell.ColumnIndex, model.CellFormula, includeShared:=False) Then
                    Throw UnsupportedOperation("Using a grouped result formula for Goal Seek")
                End If
                If candidateCell?.CellFormula IsNot Nothing OrElse
                   IsGroupedFormulaCell(inputPart, changingCell.SheetName, changingCell.RowIndex, changingCell.ColumnIndex, candidateCell?.CellFormula) Then
                    Throw New ArgumentException("Expected a single changing cell without a formula.", NameOf(changingCell))
                End If

                Dim calculation As New FormulaCalculation(Me)
                Dim left = lowerBound
                Dim right = upperBound
                Dim leftResult = calculation.EvaluateGoalSeekInput(formulaCell, changingCell, left)
                If Math.Abs(leftResult - targetValue) <= resultTolerance Then
                    solution = left
                    Return True
                End If
                Dim rightResult = calculation.EvaluateGoalSeekInput(formulaCell, changingCell, right)
                If Math.Abs(rightResult - targetValue) <= resultTolerance Then
                    solution = right
                    Return True
                End If
                If Not GoalSeekFinite(leftResult) OrElse Not GoalSeekFinite(rightResult) OrElse
                   (leftResult < targetValue) = (rightResult < targetValue) Then Return False

                Dim increasing = leftResult < targetValue
                For iteration = 1 To maxIterations
                    Dim middle = left / 2.0 + right / 2.0
                    If middle = left OrElse middle = right Then Exit For
                    Dim result = calculation.EvaluateGoalSeekInput(formulaCell, changingCell, middle)
                    If Not GoalSeekFinite(result) Then Return False
                    If Math.Abs(result - targetValue) <= resultTolerance Then
                        solution = middle
                        Return True
                    End If
                    If (result < targetValue) = increasing Then
                        left = middle
                    Else
                        right = middle
                    End If
                Next
                Return False
            End Using
        End Function

        Private Shared Function GoalSeekFinite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        Private NotInheritable Partial Class FormulaCalculation

            Friend Function EvaluateGoalSeekInput(formulaCell As ExcelCell, changingCell As ExcelCell, candidate As Double) As Double
                Dim location As New FormulaLocation(_owner, changingCell.SheetName, changingCell.RowIndex, changingCell.ColumnIndex)
                Dim run As New CalculationRun(_run, New Dictionary(Of FormulaLocation, Object) From {{location, candidate}})
                Dim evaluation As New FormulaCalculation(_owner, run, Me)
                Dim actual = evaluation.ReadCell(formulaCell.SheetName, formulaCell.RowIndex, formulaCell.ColumnIndex)
                If run.IterationWorkbook IsNot Nothing Then Throw _owner.UnsupportedOperation("Using iterative circular calculation for Goal Seek")
                Return If(TypeOf actual Is Double, DirectCast(actual, Double), Double.NaN)
            End Function

        End Class

    End Class

End Namespace
