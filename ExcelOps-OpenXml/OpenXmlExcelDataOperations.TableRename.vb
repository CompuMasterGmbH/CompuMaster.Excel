Imports System.IO
Imports System.Text
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports ChartXml = DocumentFormat.OpenXml.Drawing.Charts
Imports ExtendedChartXml = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing
Imports OfficeExcel = DocumentFormat.OpenXml.Office.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Renames an Excel table and updates its references in the workbook.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the existing table.</param>
        ''' <param name="newName">A valid table name that is unique in the workbook.</param>
        ''' <remarks>Updates structured references, defined names, supported worksheet rules and chart formulas,
        ''' and local worksheet-based PivotTable cache sources. Formulas retain their saved values until recalculation.
        ''' Text literals and references in other workbooks retain their original text.</remarks>
        Public Sub RenameExcelTable(sheetName As String, tableName As String, newName As String)
            ValidateEditableDefinedName(newName)
            Using LockWorkbookOperation()
                Dim sheet = GetWorksheetPart(sheetName)
                Dim part = FindTableForFiltering(sheet, tableName)
                Dim table = CurrentTable(part)
                Dim oldName = table.DisplayName.Value
                If String.Equals(oldName, newName, StringComparison.Ordinal) Then Return
                If If(WorkbookPart.Workbook.WorkbookProtection?.LockStructure?.Value, False) OrElse
                   If(sheet.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Renaming a table in a protected workbook or worksheet")

                Dim nameConflict = WorkbookPart.Workbook.DefinedNames?.Elements(Of DefinedName)().
                    Any(Function(name) TableNamesEqual(name.Name?.Value, newName))
                If If(nameConflict, False) OrElse WorkbookPart.WorksheetParts.SelectMany(Function(item) item.TableDefinitionParts).
                    Any(Function(item) item IsNot part AndAlso
                        (TableNamesEqual(CurrentTable(item).DisplayName?.Value, newName) OrElse TableNamesEqual(CurrentTable(item).Name?.Value, newName))) Then
                    Throw New ArgumentException("The new name conflicts with a table or defined name.", NameOf(newName))
                End If
                If If(table.TableType?.Value, TableValues.Worksheet) <> TableValues.Worksheet OrElse part.Parts.Any() Then
                    Throw UnsupportedOperation("Renaming a table with external or XML-mapped data")
                End If

                Dim sheetId = WorkbookPart.GetIdOfPart(sheet)
                Dim tableId = sheet.GetIdOfPart(part)
                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            RenameTableReferences(book, oldName, newName)
                            Dim targetSheet = DirectCast(book.GetPartById(sheetId), WorksheetPart)
                            Dim target = DirectCast(targetSheet.GetPartById(tableId), TableDefinitionPart).Table
                            target.Name = newName
                            target.DisplayName = newName
                            target.Save()
                        End Sub, resetFormulaResults:=False)
                    changes.Apply()
                End Using
            End Using
        End Sub

        Private Sub RenameTableReferences(book As WorkbookPart, oldName As String, newName As String)
            Dim localNames = If(book.Workbook.DefinedNames?.Elements(Of DefinedName)(), Enumerable.Empty(Of DefinedName)()).
                Where(Function(item) item.LocalSheetId IsNot Nothing AndAlso TableNamesEqual(item.Name?.Value, oldName)).
                Select(Function(item) item.LocalSheetId.Value).ToHashSet()
            Dim sheets = book.Workbook.Sheets.Elements(Of Sheet)().ToArray()
            Dim workbookName = If(String.IsNullOrEmpty(WorkbookFilePath), Nothing, Path.GetFileName(WorkbookFilePath))
            Dim scopedNames As New HashSet(Of String)(sheets.Where(Function(item, index) localNames.Contains(CUInt(index))).
                Select(Function(item) item.Name.Value), StringComparer.OrdinalIgnoreCase)

            For Each definition In If(book.Workbook.DefinedNames?.Elements(Of DefinedName)(), Enumerable.Empty(Of DefinedName)())
                Dim scope = definition.LocalSheetId?.Value
                Dim shadowed = scope.HasValue AndAlso localNames.Contains(scope.Value)
                definition.Text = RewriteTableName(definition.Text, oldName, newName, shadowed, scopedNames, workbookName)
            Next
            Dim caches = New HashSet(Of PivotTableCacheDefinitionPart)(book.PivotTableCacheDefinitionParts)
            For index = 0 To sheets.Length - 1
                Dim part = book.GetPartById(sheets(index).Id.Value)
                Dim sheet = TryCast(part, WorksheetPart)
                Dim chartSheet = TryCast(part, ChartsheetPart)
                Dim shadowed = localNames.Contains(CUInt(index))
                Dim rewrite As Func(Of String, String) =
                    Function(formula) RewriteTableName(formula, oldName, newName, shadowed, scopedNames, workbookName)
                If sheet IsNot Nothing Then
                    Dim changed As Boolean = False
                    For Each formula In sheet.Worksheet.Descendants(Of OpenXmlLeafTextElement)().
                        Where(Function(item) TypeOf item Is CellFormula OrElse TypeOf item Is Formula OrElse
                            TypeOf item Is Formula1 OrElse TypeOf item Is Formula2 OrElse TypeOf item Is OfficeExcel.Formula)
                        changed = RewriteTableReferenceText(formula, rewrite) OrElse changed
                    Next
                    If changed Then SaveWorksheet(sheet.Worksheet, sheet)
                    For Each tablePart In sheet.TableDefinitionParts
                        changed = False
                        For Each formula In tablePart.Table.Descendants(Of OpenXmlLeafTextElement)().
                            Where(Function(item) TypeOf item Is CalculatedColumnFormula OrElse TypeOf item Is TotalsRowFormula)
                            changed = RewriteTableReferenceText(formula, rewrite) OrElse changed
                        Next
                        If changed Then tablePart.Table.Save()
                    Next
                    For Each pivot In sheet.PivotTableParts
                        If pivot.PivotTableCacheDefinitionPart IsNot Nothing Then caches.Add(pivot.PivotTableCacheDefinitionPart)
                    Next
                End If
                Dim drawings = If(sheet?.DrawingsPart, chartSheet?.DrawingsPart)
                If drawings Is Nothing Then Continue For
                For Each chart In drawings.ChartParts
                    Dim changed As Boolean = False
                    For Each formula In chart.ChartSpace.Descendants(Of ChartXml.Formula)()
                        changed = RewriteTableReferenceText(formula, rewrite) OrElse changed
                    Next
                    If changed Then chart.ChartSpace.Save()
                Next
                For Each chart In drawings.Parts.Select(Function(item) item.OpenXmlPart).OfType(Of ExtendedChartPart)()
                    Dim changed As Boolean = False
                    For Each formula In chart.ChartSpace.Descendants(Of ExtendedChartXml.Formula)()
                        changed = RewriteTableReferenceText(formula, rewrite) OrElse changed
                    Next
                    If changed Then chart.ChartSpace.Save()
                Next
            Next

            For Each cache In caches
                Dim source = LocalPivotWorksheetSource(cache.PivotCacheDefinition)
                If source Is Nothing OrElse Not TableNamesEqual(source.Name?.Value, oldName) Then Continue For
                If source.Sheet IsNot Nothing AndAlso scopedNames.Contains(source.Sheet.Value) Then Continue For
                source.Name = newName
                cache.PivotCacheDefinition.Save()
            Next
        End Sub

        Private Shared Function RewriteTableReferenceText(formula As OpenXmlLeafTextElement, rewrite As Func(Of String, String)) As Boolean
            Dim revised = rewrite(formula.Text)
            If String.Equals(revised, formula.Text, StringComparison.Ordinal) Then Return False
            formula.Text = revised
            Return True
        End Function

        Private Shared Function TableNamesEqual(left As String, right As String) As Boolean
            Return String.Equals(left, right, StringComparison.OrdinalIgnoreCase)
        End Function

        Private Shared Function RewriteTableName(formula As String, oldName As String, newName As String, locallyShadowed As Boolean,
                                                 scopedNames As HashSet(Of String), workbookName As String) As String
            If String.IsNullOrEmpty(formula) OrElse formula.IndexOf(oldName, StringComparison.OrdinalIgnoreCase) < 0 Then Return formula
            Dim result As New StringBuilder(formula.Length)
            Dim bindings As New List(Of (First As Integer, Last As Integer))
            Dim index = 0
            Dim qualifier As String = Nothing
            While index < formula.Length
                Dim start = index
                Dim literal = FormulaString.Match(formula, index)
                Dim sheet = FormulaSheet.Match(formula, index)
                If literal.Success Then
                    index += literal.Length
                ElseIf sheet.Success Then
                    qualifier = sheet.Groups("name").Value.Trim("'"c).Replace("''", "'")
                    index += sheet.Length
                    result.Append(formula, start, index - start)
                    Continue While
                ElseIf formula(index) = "["c Then
                    index = ReadTableSelector(formula, index)
                Else
                    Dim token = FormulaName.Match(formula, index)
                    If token.Success Then
                        index += token.Length
                        Dim after = SkipWhitespace(formula, index)
                        If after < formula.Length AndAlso formula(after) = "("c Then
                            AddLocalTableNameBindings(formula, after, token.Value, oldName, bindings)
                        ElseIf TableNamesEqual(token.Value, oldName) AndAlso
                               (qualifier Is Nothing OrElse qualifier.IndexOf("["c) < 0) AndAlso
                               (qualifier IsNot Nothing OrElse start = 0 OrElse formula(start - 1) <> "!"c) Then
                            Dim structured = index < formula.Length AndAlso formula(index) = "["c
                            Dim shadowed = If(qualifier Is Nothing, locallyShadowed,
                                Not TableNamesEqual(qualifier, workbookName) AndAlso scopedNames.Contains(qualifier))
                            If structured OrElse (Not shadowed AndAlso Not bindings.Any(Function(item) token.Index >= item.First AndAlso token.Index < item.Last)) Then
                                result.Append(newName)
                                qualifier = Nothing
                                Continue While
                            End If
                        End If
                    Else
                        Dim number = FormulaNumber.Match(formula, index)
                        index += If(number.Success, number.Length, 1)
                    End If
                End If
                result.Append(formula, start, index - start)
                qualifier = Nothing
            End While
            Return result.ToString()
        End Function

        Private Shared Sub AddLocalTableNameBindings(formula As String, opening As Integer, functionName As String, name As String,
                                                     bindings As List(Of (First As Integer, Last As Integer)))
            Dim normalized = If(functionName.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase), functionName.Substring(6), functionName)
            Dim isLet = TableNamesEqual(normalized, "LET")
            If Not isLet AndAlso Not TableNamesEqual(normalized, "LAMBDA") Then Return
            Dim arguments = ReadTableNameFunctionArguments(formula, opening)
            Dim count = arguments.Count
            For index = 0 To count - If(isLet, 3, 2) Step If(isLet, 2, 1)
                Dim declaration = arguments(index)
                Dim identifier = formula.Substring(declaration.First, declaration.Last - declaration.First).Trim()
                If Not TableNamesEqual(identifier, name) AndAlso Not TableNamesEqual(identifier, "_xlpm." & name) Then Continue For
                bindings.Add(declaration)
                Dim firstInScope = arguments(If(isLet, index + 2, count - 1)).First
                bindings.Add((firstInScope, arguments(count - 1).Last))
            Next
        End Sub

        Private Shared Function ReadTableNameFunctionArguments(formula As String, opening As Integer) As List(Of (First As Integer, Last As Integer))
            Dim result As New List(Of (First As Integer, Last As Integer))
            Dim first = opening + 1
            Dim index = first
            Dim nesting = 0
            While index < formula.Length
                Dim literal = FormulaString.Match(formula, index)
                Dim sheet = FormulaSheet.Match(formula, index)
                If literal.Success OrElse sheet.Success Then
                    index += If(literal.Success, literal.Length, sheet.Length)
                    Continue While
                End If
                Select Case formula(index)
                    Case "["c
                        index = ReadTableSelector(formula, index)
                        Continue While
                    Case "("c, "{"c
                        nesting += 1
                    Case ")"c
                        If nesting = 0 Then
                            result.Add((first, index))
                            Return result
                        End If
                        nesting -= 1
                    Case "}"c
                        nesting -= 1
                    Case ","c, ";"c
                        If nesting = 0 Then
                            result.Add((first, index))
                            first = index + 1
                        End If
                End Select
                index += 1
            End While
            Throw New NotSupportedException("A table reference occurs in an incomplete LET or LAMBDA formula.")
        End Function

    End Class

End Namespace
