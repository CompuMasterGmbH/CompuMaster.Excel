Imports System.Globalization
Imports ClosedXML.Excel

Namespace ExcelOps

    Partial Public Class ClosedXmlExcelDataOperations

        ''' <inheritdoc/>
        ''' <remarks>ClosedXML can copy ordinary worksheets. Excel-style reference rewriting and moving worksheets are unsupported.</remarks>
        Protected Overrides Function TransferSheetsCore(sheetNames As IReadOnlyList(Of String), targetWorkbook As ExcelDataOperationsBase,
                                                        targetSheetIndex As Integer, move As Boolean,
                                                        formulaMode As CopyWorksheetFormulaMode) As IReadOnlyList(Of String)
            If move Then Throw Unsupported("moving whole worksheets between workbooks")
            Dim target = TryCast(targetWorkbook, ClosedXmlExcelDataOperations)
            If target Is Nothing Then Throw Unsupported("copying worksheets between different engines")
            target.EnsureOrdinarySheetTabs()

            Dim sourceSheets = sheetNames.Select(AddressOf Worksheet).ToArray()
            For Each source In sourceSheets
                ValidateCopySource(source)
                If formulaMode = CopyWorksheetFormulaMode.ExcelCompatible AndAlso
                    (source.CellsUsed().Any(Function(cell) cell.HasFormula) OrElse source.DefinedNames.Any() OrElse
                     source.ConditionalFormats.Any() OrElse source.DataValidations.Any() OrElse source.Tables.Any() OrElse
                     source.PivotTables.Any() OrElse source.SparklineGroups.Any()) Then
                    Throw Unsupported("Excel-compatible formula and reference rewriting during worksheet copies. Use PreserveFormulas for eligible worksheets")
                End If
            Next

            Dim usedNames As New HashSet(Of String)(target.SheetNames(), StringComparer.OrdinalIgnoreCase)
            Dim names = sourceSheets.Select(Function(source) AvailableSheetName(source.Name, usedNames)).ToArray()
            Try
                For index = 0 To sourceSheets.Length - 1
                    Dim source = sourceSheets(index)
                    Dim copied = source.CopyTo(target.Workbook, names(index), targetSheetIndex + index + 1)
                    copied.Protection = source.Protection
                    copied.TabColor = source.TabColor
                    If source.ActiveCell IsNot Nothing Then copied.ActiveCell = copied.Cell(source.ActiveCell.Address)
                    For Each cell In source.CellsUsed().Where(Function(candidate) candidate.HasFormula)
                        Dim destinationCell = copied.Cell(cell.Address.RowNumber, cell.Address.ColumnNumber)
                        destinationCell.Clear(XLClearOptions.Contents)
                        destinationCell.FormulaA1 = cell.FormulaA1
                    Next
                Next
            Catch ex As Exception
                For Each name In names.Reverse()
                    Dim copied As IXLWorksheet = Nothing
                    If target.Workbook.TryGetWorksheet(name, copied) Then copied.Delete()
                Next
                If TypeOf ex Is NotImplementedException Then
                    Throw New NotSupportedException("ClosedXML cannot copy the requested worksheets.", ex)
                End If
                Throw
            End Try
            target.RecalculationRequired = True
            Return names
        End Function

        Private Sub ValidateCopySource(source As IXLWorksheet)
            If _worksheetsWithCharts.Contains(source.Name) Then Throw Unsupported("copying worksheets that contain charts")
            If source.CellsUsed().Any(Function(cell) cell.HasArrayFormula) Then Throw Unsupported("copying worksheets that contain array formulas")
        End Sub

        Private Shared Function AvailableSheetName(name As String, usedNames As HashSet(Of String)) As String
            If usedNames.Add(name) Then Return name
            Dim number = 2
            Dim candidate As String
            Do
                Dim suffix = " (" & number.ToString(CultureInfo.InvariantCulture) & ")"
                Dim length = Math.Min(name.Length, 31 - suffix.Length)
                If Char.IsHighSurrogate(name(length - 1)) Then length -= 1
                candidate = name.Substring(0, length) & suffix
                number += 1
            Loop Until usedNames.Add(candidate)
            Return candidate
        End Function
    End Class

End Namespace
