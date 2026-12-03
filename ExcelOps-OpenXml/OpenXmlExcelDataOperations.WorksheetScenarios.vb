Imports System.Globalization
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads Scenario Manager records and their changing cells from a worksheet.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Detached scenarios in worksheet order.</returns>
        Public Function GetWorksheetScenarios(sheetName As String) As IReadOnlyList(Of ExcelWorksheetScenario)
            Using LockWorkbookOperation()
                Dim group = GetWorksheetPart(sheetName).Worksheet.GetFirstChild(Of Scenarios)()
                If group Is Nothing Then Return Array.Empty(Of ExcelWorksheetScenario)()
                Return Array.AsReadOnly(group.Elements(Of Scenario)().Select(
                    Function(scenario, index) New ExcelWorksheetScenario(DecodeText(scenario.Name.Value), ReadScenarioText(scenario.User),
                        ReadScenarioText(scenario.Comment), If(scenario.Locked?.Value, False), If(scenario.Hidden?.Value, False),
                        group.Current IsNot Nothing AndAlso group.Current.Value = CUInt(index), group.Show IsNot Nothing AndAlso group.Show.Value = CUInt(index),
                        scenario.Elements(Of InputCells)().Select(Function(input) New ExcelScenarioInput(ReadWhatIfInput(sheetName, input.CellReference?.Value),
                            ReadScenarioText(input.Val), input.NumberFormatId?.Value, If(input.Deleted?.Value, False))))).ToArray())
            End Using
        End Function

        ''' <summary>Reads the result ranges saved for a Scenario Manager summary.</summary>
        ''' <param name="sheetName">Name of the worksheet that contains the scenarios.</param>
        ''' <returns>Saved result references. An empty list means no summary input ranges were stored.</returns>
        Public Function GetWorksheetScenarioSummaryRanges(sheetName As String) As IReadOnlyList(Of ExcelRange)
            Using LockWorkbookOperation()
                Dim reference = GetWorksheetPart(sheetName).Worksheet.GetFirstChild(Of Scenarios)()?.SequenceOfReferences?.InnerText
                Return Array.AsReadOnly(If(reference, "").Split({" "c, ChrW(9), ChrW(10), ChrW(13)}, StringSplitOptions.RemoveEmptyEntries).
                    Select(Function(address) New ExcelRange(sheetName, address)).ToArray())
            End Using
        End Function

        ''' <summary>Creates or replaces a named scenario on a worksheet.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="name">Name shown in Scenario Manager.</param>
        ''' <param name="inputs">Up to 32 distinct changing cells and their saved values.</param>
        ''' <param name="author">Optional author to store in the file.</param>
        ''' <param name="comment">Optional scenario comment.</param>
        ''' <param name="locked">Whether protection prevents edits to this scenario.</param>
        ''' <param name="hidden">Whether protection hides this scenario.</param>
        ''' <remarks>Updates the saved definition. Use <see cref="ApplyWorksheetScenario"/> to write its values to the worksheet.</remarks>
        Public Sub SetWorksheetScenario(sheetName As String, name As String, inputs As IReadOnlyList(Of ExcelScenarioInput),
                                        Optional author As String = Nothing, Optional comment As String = Nothing,
                                        Optional locked As Boolean = False, Optional hidden As Boolean = False)
            If String.IsNullOrWhiteSpace(name) OrElse name.Length > 255 Then Throw New ArgumentException("Expected a scenario name of at most 255 characters.", NameOf(name))
            If inputs Is Nothing Then Throw New ArgumentNullException(NameOf(inputs))
            Dim cells = inputs.ToArray()
            If cells.Length < 1 OrElse cells.Length > 32 Then Throw New ArgumentException("Expected 1 to 32 scenario input cells.", NameOf(inputs))
            Dim addresses As New HashSet(Of (Integer, Integer))
            Dim replacement As New Scenario With {
                .Name = EncodeText(name), .Locked = locked, .Hidden = hidden, .Count = CUInt(cells.Length)
            }
            If author IsNot Nothing Then replacement.User = EncodeText(author)
            If comment IsNot Nothing Then replacement.Comment = EncodeText(comment)
            For Each item In cells
                If item?.Cell Is Nothing OrElse item.IsDeleted OrElse If(item.StoredValue?.Length, 0) > 255 Then
                    Throw New ArgumentException("Expected a changing cell with a scenario value of at most 255 characters.", NameOf(inputs))
                End If
                Dim cell = item.Cell
                ValidateAddress(cell)
                ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
                If Not String.Equals(sheetName, cell.SheetName, StringComparison.OrdinalIgnoreCase) OrElse Not addresses.Add((cell.RowIndex, cell.ColumnIndex)) Then
                    Throw New ArgumentException("Expected distinct input cells on the scenario worksheet.", NameOf(inputs))
                End If
                Dim stored As New InputCells With {.CellReference = cell.Address, .Val = EncodeText(If(item.StoredValue, ""))}
                If item.NumberFormatId.HasValue Then stored.NumberFormatId = item.NumberFormatId.Value
                replacement.AppendChild(stored)
            Next
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                ValidateScenarioWorksheet(part.Worksheet)
                Dim group = part.Worksheet.GetFirstChild(Of Scenarios)()
                If group Is Nothing Then
                    group = New Scenarios()
                    part.Worksheet.AddChild(group)
                End If
                Dim previous = group.Elements(Of Scenario)().SingleOrDefault(Function(item) String.Equals(DecodeText(item.Name.Value), name, StringComparison.OrdinalIgnoreCase))
                If previous Is Nothing Then
                    group.AppendChild(replacement)
                Else
                    group.ReplaceChild(replacement, previous)
                End If
                _changedSheets.Add(part)
            End Using
        End Sub

        ''' <summary>Applies saved scenario values to their changing cells.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="name">Name of the stored scenario.</param>
        ''' <param name="immediatelyCalculate">Whether to recalculate the workbook before committing the new values.</param>
        ''' <remarks>Uses the workbook's invariant numeric values and preserves literal text and cell styles. Updates the selected and
        ''' last-shown scenario indicators. Existing scenario summary sheets retain their saved results.</remarks>
        Public Sub ApplyWorksheetScenario(sheetName As String, name As String, Optional immediatelyCalculate As Boolean = False)
            If String.IsNullOrWhiteSpace(name) Then Throw New ArgumentException("Expected a scenario name.", NameOf(name))
            Using LockWorkbookOperation()
                If immediatelyCalculate Then EnsureCalculationEnabled()
                Using prepared = Clone()
                    prepared.ApplyStoredWorksheetScenario(sheetName, name)
                    If immediatelyCalculate Then prepared.RecalculateAll()
                    Using changes As New StagedWorkbookChanges()
                        changes.AddFrom(Me, prepared)
                        changes.Apply()
                    End Using
                End Using
            End Using
        End Sub

        Private Sub ApplyStoredWorksheetScenario(sheetName As String, name As String)
            Dim part = GetWorksheetPart(sheetName)
            ValidateScenarioWorksheet(part.Worksheet)
            Dim group = part.Worksheet.GetFirstChild(Of Scenarios)()
            Dim scenarios = If(group?.Elements(Of Scenario)().ToArray(), Array.Empty(Of Scenario)())
            Dim index = Array.FindIndex(scenarios, Function(item) String.Equals(DecodeText(item.Name.Value), name, StringComparison.OrdinalIgnoreCase))
            If index < 0 Then Throw New ArgumentException("The worksheet has no scenario with that name.", NameOf(name))
            Dim visited As New HashSet(Of (Integer, Integer))
            Dim blocked = MergedCells(sheetName).Concat(part.PivotTableParts.Select(Function(pivot) pivot.PivotTableDefinition?.Location?.Reference?.Value).
                Where(Function(reference) reference IsNot Nothing).Select(Function(reference) New ExcelRange(sheetName, reference))).ToArray()
            For Each entry In scenarios(index).Elements(Of InputCells)()
                Dim cell = ReadWhatIfInput(sheetName, entry.CellReference?.Value)
                If cell Is Nothing OrElse If(entry.Deleted?.Value, False) OrElse Not visited.Add((cell.RowIndex, cell.ColumnIndex)) Then
                    Throw UnsupportedOperation("Applying a scenario with missing, deleted or repeated changing cells")
                End If
                Dim existing = GetCell(sheetName, cell.RowIndex, cell.ColumnIndex)
                If IsGroupedFormulaCell(part, sheetName, cell.RowIndex, cell.ColumnIndex, existing?.CellFormula) OrElse
                   blocked.Any(Function(area) CellIsInRange(cell.RowIndex, cell.ColumnIndex, area)) Then
                    Throw UnsupportedOperation("Applying a scenario to merged cells, PivotTable reports or grouped formulas")
                End If
                Dim stored = ReadScenarioText(entry.Val)
                Dim number As Double
                Dim value As Object = If(String.IsNullOrEmpty(stored), Nothing, stored)
                If Double.TryParse(stored, NumberStyles.Float, CultureInfo.InvariantCulture, number) AndAlso
                   Not Double.IsNaN(number) AndAlso Not Double.IsInfinity(number) Then value = number
                EditCell(sheetName, cell.RowIndex, cell.ColumnIndex, CreateCellPayload(value), calculateOnEdit:=False)
            Next
            group.Current = CUInt(index)
            group.Show = CUInt(index)
            _changedSheets.Add(part)
        End Sub

        Private Shared Function ReadScenarioText(value As StringValue) As String
            Return If(value Is Nothing, Nothing, DecodeText(value.Value))
        End Function

        Private Sub ValidateScenarioWorksheet(sheet As Worksheet)
            If If(sheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Editing scenarios on a protected worksheet")
        End Sub

    End Class

End Namespace
