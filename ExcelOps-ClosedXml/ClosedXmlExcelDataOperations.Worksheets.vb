Imports ClosedXML.Excel

Namespace ExcelOps

    Partial Public Class ClosedXmlExcelDataOperations

        ''' <inheritdoc/>
        Public Overrides Function SheetNames() As List(Of String)
            If _chartSheetNames.Count <> 0 Then Return New List(Of String)(_tabs)
            Return WorkSheetNames()
        End Function

        ''' <inheritdoc/>
        Public Overrides Function WorkSheetNames() As List(Of String)
            Return Workbook.Worksheets.OrderBy(Function(sheet) sheet.Position).Select(Function(sheet) sheet.Name).ToList()
        End Function

        ''' <inheritdoc/>
        Public Overrides Function ChartSheetNames() As List(Of String)
            Return New List(Of String)(_chartSheetNames)
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub CleanupRangeNames()
            Workbook.DefinedNames.DeleteAll()
            For Each sheet In Workbook.Worksheets
                sheet.DefinedNames.DeleteAll()
            Next
            RecalculationRequired = True
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AddColumn(sheetName As String, columnIndex As Integer, columns As Integer, updateFormulasAndReferences As Boolean)
            ValidateStructuralChange(updateFormulasAndReferences)
            StructuralEnd(columnIndex, columns, XLHelper.MaxColumnNumber, NameOf(columns))
            Worksheet(sheetName).Column(columnIndex + 1).InsertColumnsBefore(columns)
            AfterCellEdit()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AddRow(sheetName As String, rowIndex As Integer, rows As Integer, updateFormulasAndReferences As Boolean)
            ValidateStructuralChange(updateFormulasAndReferences)
            StructuralEnd(rowIndex, rows, XLHelper.MaxRowNumber, NameOf(rows))
            Worksheet(sheetName).Row(rowIndex + 1).InsertRowsAbove(rows)
            AfterCellEdit()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AddCells(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer,
                                      shiftDirection As CellInsertShiftDirection, updateFormulasAndReferences As Boolean)
            ValidateStructuralChange(updateFormulasAndReferences)
            Dim lastRow = StructuralEnd(rowIndex, rows, XLHelper.MaxRowNumber, NameOf(rows))
            Dim lastColumn = StructuralEnd(columnIndex, columns, XLHelper.MaxColumnNumber, NameOf(columns))
            Dim area = WorksheetArea(sheetName, rowIndex, columnIndex, lastRow, lastColumn)
            Select Case shiftDirection
                Case CellInsertShiftDirection.ShiftCellsRight
                    area.InsertColumnsBefore(columns)
                Case CellInsertShiftDirection.ShiftCellsDown
                    area.InsertRowsAbove(rows)
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(shiftDirection))
            End Select
            AfterCellEdit()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RemoveColumns(sheetName As String, startColumnIndex As Integer, columns As Integer, updateFormulasAndReferences As Boolean)
            ValidateStructuralChange(updateFormulasAndReferences)
            Dim last = StructuralEnd(startColumnIndex, columns, XLHelper.MaxColumnNumber, NameOf(columns))
            Worksheet(sheetName).Columns(startColumnIndex + 1, last + 1).Delete()
            AfterCellEdit()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RemoveRows(sheetName As String, startRowIndex As Integer, rows As Integer, updateFormulasAndReferences As Boolean)
            ValidateStructuralChange(updateFormulasAndReferences)
            Dim last = StructuralEnd(startRowIndex, rows, XLHelper.MaxRowNumber, NameOf(rows))
            Worksheet(sheetName).Rows(startRowIndex + 1, last + 1).Delete()
            AfterCellEdit()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RemoveCells(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer,
                                         shiftDirection As CellRemoveShiftDirection, updateFormulasAndReferences As Boolean)
            ValidateStructuralChange(updateFormulasAndReferences)
            Dim lastRow = StructuralEnd(rowIndex, rows, XLHelper.MaxRowNumber, NameOf(rows))
            Dim lastColumn = StructuralEnd(columnIndex, columns, XLHelper.MaxColumnNumber, NameOf(columns))
            Dim area = WorksheetArea(sheetName, rowIndex, columnIndex, lastRow, lastColumn)
            Select Case shiftDirection
                Case CellRemoveShiftDirection.ShiftCellsLeft
                    area.Delete(XLShiftDeletedCells.ShiftCellsLeft)
                Case CellRemoveShiftDirection.ShiftCellsUp
                    area.Delete(XLShiftDeletedCells.ShiftCellsUp)
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(shiftDirection))
            End Select
            AfterCellEdit()
        End Sub

        Private Sub ValidateStructuralChange(updateFormulasAndReferences As Boolean)
            ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If (_worksheetsWithCharts.Count > 0 OrElse _chartSheetNames.Count > 0) AndAlso
                Not LoadOptions.AllowKnownStructuralReferenceDifferences Then
                Throw Unsupported("automatically updating chart references during structural changes")
            End If
        End Sub

        Private Shared Function StructuralEnd(firstIndex As Integer, count As Integer, limit As Integer, parameterName As String) As Integer
            If firstIndex < 0 OrElse firstIndex >= limit Then Throw New ArgumentOutOfRangeException(NameOf(firstIndex))
            If count <= 0 OrElse count > limit - firstIndex Then Throw New ArgumentOutOfRangeException(parameterName)
            Return firstIndex + count - 1
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub AddSheet(sheetName As String, beforeSheetName As String)
            EnsureOrdinarySheetTabs()
            If String.IsNullOrEmpty(beforeSheetName) Then
                Workbook.Worksheets.Add(sheetName)
            Else
                Workbook.Worksheets.Add(sheetName, Worksheet(beforeSheetName).Position)
            End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RemoveSheet(sheetName As String)
            EnsureOrdinarySheetTabs()
            Dim sheet = Worksheet(sheetName)
            If Workbook.Worksheets.Count = 1 Then Throw New InvalidOperationException("The workbook must contain at least one worksheet.")
            EnsureAnotherVisibleSheet(sheet)
            Dim wasActive = sheet.TabActive
            sheet.Delete()
            _worksheetsWithCharts.Remove(sheetName)
            If wasActive Then SelectSheet(SelectedSheetName())
            AfterCellEdit()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RenameWorksheet(sheetName As String, newSheetName As String, updateFormulasAndReferences As Boolean)
            ValidateStructuralChange(updateFormulasAndReferences)
            EnsureOrdinarySheetTabs()
            Worksheet(sheetName).Name = newSheetName
            If _worksheetsWithCharts.Remove(sheetName) Then _worksheetsWithCharts.Add(newSheetName)
            AfterCellEdit()
        End Sub

        Private Sub EnsureOrdinarySheetTabs()
            If _chartSheetNames.Count > 0 Then Throw Unsupported("changing worksheet tabs in a workbook with chart sheets")
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function SelectedSheetName() As String
            Dim active = Workbook.Worksheets.FirstOrDefault(Function(sheet) sheet.TabActive AndAlso sheet.Visibility = XLWorksheetVisibility.Visible)
            If active Is Nothing Then
                active = Workbook.Worksheets.OrderBy(Function(sheet) sheet.Position).First(Function(sheet) sheet.Visibility = XLWorksheetVisibility.Visible)
            End If
            Return active.Name
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub SelectSheet(sheetName As String)
            Dim sheet = Worksheet(sheetName)
            If sheet.Visibility <> XLWorksheetVisibility.Visible Then Throw New InvalidOperationException("A hidden worksheet cannot be selected.")
            For Each candidate As IXLWorksheet In Workbook.Worksheets
                candidate.TabSelected = candidate Is sheet
            Next
            sheet.TabActive = True
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub SelectSheet(sheetIndex As Integer)
            Dim names = SheetNames()
            If sheetIndex < 0 OrElse sheetIndex >= names.Count Then Throw New ArgumentOutOfRangeException(NameOf(sheetIndex))
            SelectSheet(names(sheetIndex))
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub SelectCell(cell As ExcelCell)
            ValidateAddress(cell)
            Dim target = CellAt(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
            SelectSheet(cell.SheetName)
            target.Worksheet.ActiveCell = target
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub HideSheet(sheetName As String, stronglyHide As Boolean)
            Dim sheet = Worksheet(sheetName)
            EnsureAnotherVisibleSheet(sheet)
            Dim wasActive = sheet.TabActive
            sheet.Visibility = If(stronglyHide, XLWorksheetVisibility.VeryHidden, XLWorksheetVisibility.Hidden)
            sheet.TabSelected = False
            If wasActive Then SelectSheet(SelectedSheetName())
        End Sub

        Private Sub EnsureAnotherVisibleSheet(sheet As IXLWorksheet)
            If sheet.Visibility = XLWorksheetVisibility.Visible AndAlso
                Not Workbook.Worksheets.Any(Function(other) other IsNot sheet AndAlso other.Visibility = XLWorksheetVisibility.Visible) Then
                Throw New InvalidOperationException("The workbook must contain at least one visible worksheet.")
            End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub UnhideSheet(sheetName As String)
            Worksheet(sheetName).Unhide()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function IsHiddenSheet(sheetName As String) As Boolean
            Return Worksheet(sheetName).Visibility <> XLWorksheetVisibility.Visible
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub UnprotectSheet(sheetName As String)
            Try
                Worksheet(sheetName).Unprotect()
            Catch ex As InvalidOperationException
                Throw New NotSupportedException("ClosedXML cannot remove password-based protection through this method.", ex)
            End Try
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub ProtectSheet(sheetName As String, level As ProtectionLevel)
            Dim sheet = Worksheet(sheetName)
            Dim allowed As XLSheetProtectionElements
            Select Case level
                Case ProtectionLevel.Standard
                    allowed = XLSheetProtectionElements.SelectLockedCells Or XLSheetProtectionElements.SelectUnlockedCells
                Case ProtectionLevel.StandardWithInsertDeleteRows
                    allowed = XLSheetProtectionElements.SelectLockedCells Or XLSheetProtectionElements.SelectUnlockedCells Or
                        XLSheetProtectionElements.InsertRows Or XLSheetProtectionElements.DeleteRows
                Case ProtectionLevel.SelectAndEditUnlockedCellsOnly
                    allowed = XLSheetProtectionElements.SelectUnlockedCells
                Case ProtectionLevel.SelectAndEditAllCellsButNoFurtherEditing
                    sheet.Style.Protection.Locked = False
                    allowed = XLSheetProtectionElements.SelectUnlockedCells Or XLSheetProtectionElements.SelectLockedCells
                Case ProtectionLevel.SelectNoCellsAndNoEditing
                    sheet.Style.Protection.Locked = True
                    allowed = XLSheetProtectionElements.None
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(level))
            End Select
            sheet.Protect(allowedElements:=allowed)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function IsProtectedSheet(sheetName As String) As Boolean
            Return Worksheet(sheetName).IsProtected
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub ClearSheet(sheetName As String)
            Dim sheet = Worksheet(sheetName)
            sheet.Clear(XLClearOptions.All)
            AfterCellEdit()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function IsMergedCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            Return CellAt(sheetName, rowIndex, columnIndex).IsMerged()
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub UnMergeCells(sheetName As String, rowIndex As Integer, columnIndex As Integer)
            Dim cell = CellAt(sheetName, rowIndex, columnIndex)
            cell.MergedRange()?.Unmerge()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub MergeCells(sheetName As String, fromRowIndex As Integer, fromColumnIndex As Integer, toRowIndex As Integer, toColumnIndex As Integer)
            WorksheetArea(sheetName, fromRowIndex, fromColumnIndex, toRowIndex, toColumnIndex).Merge()
            AfterCellEdit()
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Function MergedCells(sheetName As String) As List(Of ExcelRange)
            Return Worksheet(sheetName).MergedRanges.Select(Function(area) New ExcelRange(ToAddress(area.FirstCell()), ToAddress(area.LastCell()))).ToList()
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String)
            AutoFitColumns(sheetName, 0.0)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String, minimumWidth As Double)
            ValidateMinimumWidth(minimumWidth)
            Dim sheet = Worksheet(sheetName)
            EnsureAutoFitDoesNotCalculate(sheet)
            sheet.ColumnsUsed().AdjustToContents(minimumWidth, 255.0)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String, columnIndex As Integer)
            AutoFitColumns(sheetName, columnIndex, 0.0)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String, columnIndex As Integer, minimumWidth As Double)
            ValidateCoordinates(0, columnIndex)
            ValidateMinimumWidth(minimumWidth)
            Dim column = Worksheet(sheetName).Column(columnIndex + 1)
            EnsureAutoFitDoesNotCalculate(column)
            column.AdjustToContents(minimumWidth, 255.0)
        End Sub

        Private Sub EnsureAutoFitDoesNotCalculate(area As IXLRangeBase)
            If CalculationModuleDisabled AndAlso area.CellsUsed().Any(Function(cell) cell.NeedsRecalculation) Then
                Throw New FeatureDisabledException("Calculation engine")
            End If
        End Sub

        Private Shared Sub ValidateMinimumWidth(minimumWidth As Double)
            If Double.IsNaN(minimumWidth) OrElse minimumWidth < 0 OrElse minimumWidth > 255 Then Throw New ArgumentOutOfRangeException(NameOf(minimumWidth))
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function ExportChartSheetImage(chartSheetName As String) As Drawing.Image
            Throw Unsupported("rendering chart sheets")
        End Function

        ''' <inheritdoc/>
        Public Overrides Function ExportChartImage(workSheetName As String) As Drawing.Image()
            Throw Unsupported("rendering worksheet charts")
        End Function

        ''' <inheritdoc/>
        Protected Overrides Function TryCopySheetContentCore(sheetName As String, targetWorkbook As ExcelDataOperationsBase,
                                                             targetSheetName As String, copyOption As CopySheetOption) As Boolean
            Dim source = Worksheet(sheetName)
            ValidateCopySource(source)
            Dim target = TryCast(targetWorkbook, ClosedXmlExcelDataOperations)
            If target Is Nothing Then Throw Unsupported("copying worksheet content between different engines")
            Dim destination As IXLWorksheet = Nothing
            Dim exists = target.Workbook.TryGetWorksheet(targetSheetName, destination)
            Select Case copyOption
                Case CopySheetOption.TargetSheetMustNotExist
                    If exists Then Throw New InvalidOperationException("The destination worksheet already exists.")
                Case CopySheetOption.TargetSheetMustExist
                    If target._worksheetsWithCharts.Contains(targetSheetName) Then Throw Unsupported("replacing worksheet content on a sheet with charts")
            If Not exists Then Throw New InvalidOperationException("The destination worksheet does not exist.")
                Case CopySheetOption.TargetSheetMightExist
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(copyOption))
            End Select
            If target._worksheetsWithCharts.Contains(targetSheetName) Then Throw Unsupported("replacing worksheet content on a sheet with charts")
            If Not exists Then
                target.AddSheet(targetSheetName)
                destination = target.Worksheet(targetSheetName)
            End If
            CopyContent(source, destination)
            target.AfterCellEdit()
            Return True
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub CopySheetContentInternal(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetName As String)
            If targetWorkbook Is Me Then Throw New ArgumentException("The source and destination must be different workbooks.", NameOf(targetWorkbook))
            TryCopySheetContentCore(sheetName, targetWorkbook, targetSheetName, CopySheetOption.TargetSheetMustExist)
        End Sub

        Private Shared Sub CopyContent(source As IXLWorksheet, destination As IXLWorksheet)
            Dim area = source.RangeUsed(XLCellsUsedOptions.All)
            destination.Clear(XLClearOptions.All)
            If area IsNot Nothing Then
                Dim first = area.RangeAddress.FirstAddress
                destination.Cell(first.RowNumber, first.ColumnNumber).CopyFrom(area)
            End If
        End Sub
    End Class

End Namespace
