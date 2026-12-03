Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Lists the Excel tables on a worksheet.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Detached descriptions of the tables and their columns.</returns>
        Public Function GetExcelTables(sheetName As String) As IReadOnlyList(Of ExcelTableInfo)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName)
                Return Array.AsReadOnly(worksheet.TableDefinitionParts.Select(Function(part) ReadExcelTable(sheetName, CurrentTable(part))).ToArray())
            End Using
        End Function

        ''' <summary>Creates an Excel table around an existing rectangular cell range.</summary>
        ''' <param name="range">Range including the header row and at least one data row.</param>
        ''' <param name="name">A workbook-unique name for structured references.</param>
        ''' <param name="styleName">An Excel table style name, or null for the default style.</param>
        ''' <remarks>Each header cell must contain a distinct, nonempty string. The operation retains all cell values and formulas.</remarks>
        Public Sub AddExcelTable(range As ExcelRange, name As String, Optional styleName As String = Nothing)
            ValidateFormattingRange(range)
            ValidateEditableDefinedName(name)
            If range.AddressStart.RowIndex = range.AddressEnd.RowIndex Then
                Throw New ArgumentException("Expected a header and at least one data row.", NameOf(range))
            End If
            styleName = ValidateTableStyleName(styleName)
            Using LockWorkbookOperation()
                Dim sheetName = range.SheetName
                Dim sheet = GetWorksheetPart(sheetName)
                If FindScopedName(WorkbookPart.Workbook, name, Nothing) IsNot Nothing Then
                    Throw New ArgumentException("The table name conflicts with a defined name.", NameOf(name))
                End If
                Dim existing = WorkbookPart.WorksheetParts.SelectMany(Function(part) part.TableDefinitionParts).
                    Select(Function(part) CurrentTable(part)).ToArray()
                If existing.Any(Function(table) String.Equals(table.DisplayName?.Value, name, StringComparison.OrdinalIgnoreCase)) Then
                    Throw New ArgumentException("An Excel table with that name already exists.", NameOf(name))
                End If
                If sheet.TableDefinitionParts.Any(Function(part) IntersectsRange(range, New ExcelRange(sheetName, CurrentTable(part).Reference.Value))) OrElse
                    MergedCells(sheetName).Any(Function(merged) IntersectsRange(range, merged)) Then
                    Throw New ArgumentException("The table cannot overlap a table or merged cells.", NameOf(range))
                End If

                Dim columns As New TableColumns()
                Dim used As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                Dim header = range.AddressStart.RowIndex
                For columnIndex = range.AddressStart.ColumnIndex To range.AddressEnd.ColumnIndex
                    Dim cell = GetCell(sheetName, header, columnIndex)
                    Dim text = TryCast(ReadCellValue(sheetName, header, columnIndex, cell), String)
                    If cell?.CellFormula IsNot Nothing OrElse String.IsNullOrWhiteSpace(text) OrElse text.Length > 255 OrElse Not used.Add(text) Then
                        Throw New ArgumentException("Each table header must be a unique, nonempty text cell.", NameOf(range))
                    End If
                    columns.AppendChild(New TableColumn With {.Id = CUInt(used.Count), .Name = text})
                Next
                columns.Count = CUInt(used.Count)
                Dim address = WorksheetRuleAddress(range)
                Dim id = existing.Select(Function(table) If(table.Id?.Value, 0UI)).DefaultIfEmpty().Max() + 1UI
                Dim sheetId = WorkbookPart.GetIdOfPart(sheet)
                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            Dim editedSheet = DirectCast(book.GetPartById(sheetId), WorksheetPart)
                            Dim tablePart = editedSheet.AddNewPart(Of TableDefinitionPart)()
                            tablePart.Table = New Table(New AutoFilter With {.Reference = address}, columns,
                                New TableStyleInfo With {.Name = styleName, .ShowRowStripes = True}) With {
                                .Id = id, .Name = name, .DisplayName = name, .Reference = address, .TotalsRowShown = False
                            }
                            tablePart.Table.Save()
                            Dim parts = editedSheet.Worksheet.GetFirstChild(Of TableParts)()
                            If parts Is Nothing Then
                                parts = New TableParts()
                                editedSheet.Worksheet.AddChild(parts)
                            End If
                            parts.AppendChild(New TablePart With {.Id = editedSheet.GetIdOfPart(tablePart)})
                            parts.Count = CUInt(parts.ChildElements.Count)
                            SaveWorksheet(editedSheet.Worksheet, editedSheet)
                        End Sub, resetFormulaResults:=False)
                    changes.Apply()
                End Using
            End Using
        End Sub

        ''' <summary>Sets the visual style and row striping of a worksheet table.</summary>
        ''' <param name="sheetName">Worksheet containing the table.</param>
        ''' <param name="name">Name used by structured references.</param>
        ''' <param name="styleName">Excel table style name, or null for the default style.</param>
        ''' <param name="showRowStripes">Whether to use alternating row shading.</param>
        Public Sub SetExcelTableStyle(sheetName As String, name As String, styleName As String, showRowStripes As Boolean)
            styleName = ValidateTableStyleName(styleName)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName).TableDefinitionParts.SingleOrDefault(
                    Function(item) String.Equals(CurrentTable(item).DisplayName?.Value, name, StringComparison.OrdinalIgnoreCase))
                If part Is Nothing Then Throw New ArgumentException("The worksheet has no table with that name.", NameOf(name))
                Dim table = DirectCast(CurrentTable(part).CloneNode(True), Table)
                Dim style = table.GetFirstChild(Of TableStyleInfo)()
                If style Is Nothing Then
                    style = New TableStyleInfo()
                    table.AddChild(style)
                End If
                style.Name = styleName
                style.ShowRowStripes = showRowStripes
                _changedTables(part) = table
            End Using
        End Sub

        ''' <summary>Resizes the data rows of an existing worksheet table.</summary>
        ''' <param name="name">Name used in structured references.</param>
        ''' <param name="range">New rectangle, retaining the header row and original columns.</param>
        ''' <remarks>Retains the underlying cell values. Tables with totals, calculated columns or active filters require separate handling.</remarks>
        Public Sub ResizeExcelTable(name As String, range As ExcelRange)
            ValidateFormattingRange(range)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(range.SheetName)
                Dim part = FindTableForFiltering(worksheet, name)
                Dim existing = CurrentTable(part)
                Dim oldRange As New ExcelRange(range.SheetName, existing.Reference.Value)
                If oldRange.AddressStart.RowIndex <> range.AddressStart.RowIndex OrElse
                   oldRange.AddressStart.ColumnIndex <> range.AddressStart.ColumnIndex OrElse oldRange.AddressEnd.ColumnIndex <> range.AddressEnd.ColumnIndex OrElse
                   range.AddressEnd.RowIndex <= range.AddressStart.RowIndex Then
                    Throw New ArgumentException("Expected the existing header and columns with at least one data row.", NameOf(range))
                End If
                Dim filter = existing.GetFirstChild(Of AutoFilter)()
                If If(existing.TotalsRowCount?.Value, 0UI) > 0UI OrElse existing.Descendants(Of CalculatedColumnFormula)().Any() OrElse
                   (filter IsNot Nothing AndAlso filter.HasChildren) OrElse existing.GetFirstChild(Of SortState)() IsNot Nothing Then
                    Throw UnsupportedOperation("Resizing a table with totals, calculated columns, filters or a saved sort")
                End If
                If worksheet.TableDefinitionParts.Any(Function(item) item IsNot part AndAlso
                    IntersectsRange(range, New ExcelRange(range.SheetName, CurrentTable(item).Reference.Value))) OrElse
                    MergedCells(range.SheetName).Any(Function(item) IntersectsRange(range, item)) Then
                    Throw New ArgumentException("The new table range overlaps another table or merged cells.", NameOf(range))
                End If
                Dim table = DirectCast(existing.CloneNode(True), Table)
                Dim address = WorksheetRuleAddress(range)
                table.Reference = address
                Dim tableFilter = table.GetFirstChild(Of AutoFilter)()
                If tableFilter IsNot Nothing Then tableFilter.Reference = address
                _changedTables(part) = table
                ResetCalculationDependencies()
                RecalculationRequired = True
            End Using
        End Sub

        Private Function CurrentTable(part As TableDefinitionPart) As Table
            Dim edited As Table = Nothing
            Return If(_changedTables.TryGetValue(part, edited), edited, part.Table)
        End Function

        Private Shared Function ReadExcelTable(sheetName As String, table As Table) As ExcelTableInfo
            Dim style = table.GetFirstChild(Of TableStyleInfo)()
            Dim columns = table.GetFirstChild(Of TableColumns)().Elements(Of TableColumn)().Select(Function(column) column.Name.Value).ToArray()
            Dim bounds = ReadStructuralRange(table.Reference.Value, allowAbsolute:=True)
            Dim headers = CInt(If(table.HeaderRowCount?.Value, 1UI))
            Dim totals = CInt(If(table.TotalsRowCount?.Value, 0UI))
            Dim rows = If(If(table.InsertRow?.Value, False), 0, bounds.Last.Row - bounds.First.Row + 1 - headers - totals)
            Return New ExcelTableInfo(table.DisplayName.Value, sheetName, table.Reference.Value, columns, style?.Name?.Value,
                                      If(style?.ShowRowStripes?.Value, False), totals > 0, headers > 0, rows)
        End Function

        Private Sub ValidateLocallyEditableTable(sheet As WorksheetPart, part As TableDefinitionPart, table As Table, operation As String)
            If If(sheet.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then
                Throw UnsupportedOperation(operation & " in a protected worksheet")
            End If
            If If(table.TableType?.Value, TableValues.Worksheet) <> TableValues.Worksheet OrElse part.Parts.Any() OrElse
                part.ExternalRelationships.Any() Then Throw UnsupportedOperation(operation & " with external or XML-mapped data")
        End Sub

        Private Shared Function ValidateTableStyleName(style As String) As String
            If style Is Nothing Then Return "TableStyleMedium2"
            If String.IsNullOrWhiteSpace(style) Then Throw New ArgumentException("Expected a table style name.", NameOf(style))
            Return Xml.XmlConvert.VerifyXmlChars(style)
        End Function

        Private Shared Function IntersectsRange(first As ExcelRange, second As ExcelRange) As Boolean
            Return first.AddressStart.RowIndex <= second.AddressEnd.RowIndex AndAlso second.AddressStart.RowIndex <= first.AddressEnd.RowIndex AndAlso
                first.AddressStart.ColumnIndex <= second.AddressEnd.ColumnIndex AndAlso second.AddressStart.ColumnIndex <= first.AddressEnd.ColumnIndex
        End Function

    End Class

End Namespace
