Imports System.Text
Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports MergeCollection = DocumentFormat.OpenXml.Spreadsheet.MergeCells

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        Private Shared ReadOnly ExternalContentName As New Regex("\G(?:'\[[1-9][0-9]*\]'|\[[1-9][0-9]*\])!", RegexOptions.CultureInvariant)

        ''' <inheritdoc/>
        ''' <remarks>Copies formatted cell content and conditional formatting using Excel-compatible formula binding.</remarks>
        Public Overrides Sub CopySheetContentInternal(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetName As String)
            TryCopySheetContentCore(sheetName, targetWorkbook, targetSheetName, CopySheetOption.TargetSheetMustExist)
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Function TryCopySheetContentCore(sheetName As String, targetWorkbook As ExcelDataOperationsBase,
                                                            targetSheetName As String, copyOption As CopySheetOption) As Boolean
            CopySheetContentWithLocks(sheetName, targetWorkbook, targetSheetName, copyOption, CopySheetContentFormulaMode.EngineDefault, Nothing)
            Return True
        End Function

        ''' <inheritdoc/>
        Protected Overrides Sub CopySheetContentWithFormulaModeCore(sheetName As String, targetWorkbook As ExcelDataOperationsBase,
                                                                   targetSheetName As String, copyOption As CopySheetOption,
                                                                   formulaMode As CopySheetContentFormulaMode)
            CopySheetContentWithLocks(sheetName, targetWorkbook, targetSheetName, copyOption, formulaMode, Nothing)
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub CopySheetContentWithMappingCore(sheetName As String, targetWorkbook As ExcelDataOperationsBase,
                                                               targetSheetName As String, copyOption As CopySheetOption,
                                                               sheetNameMap As IReadOnlyDictionary(Of String, String))
            CopySheetContentWithLocks(sheetName, targetWorkbook, targetSheetName, copyOption, CopySheetContentFormulaMode.EngineDefault, sheetNameMap)
        End Sub

        Private Sub CopySheetContentWithLocks(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetName As String,
                                            copyOption As CopySheetOption, formulaMode As CopySheetContentFormulaMode,
                                            sheetNameMap As IReadOnlyDictionary(Of String, String))
            Dim destination = TryCast(targetWorkbook, OpenXmlExcelDataOperations)
            If destination Is Nothing Then Throw UnsupportedOperation("Copying worksheet content between different engines")
            If destination Is Me Then Throw New ArgumentException("The destination must be a different workbook.", NameOf(targetWorkbook))
            ValidateNewWorksheetName(targetSheetName, NameOf(targetSheetName))
            WorkbookApplicationCallback.ThrowIfActive()
            SyncLock WorkbookSessionLock
                WithLockedWorkbooks({Me, destination},
                    Function()
                        CopyOpenXmlSheetContent(sheetName, destination, targetSheetName, copyOption, formulaMode, sheetNameMap)
                        Return True
                    End Function)
            End SyncLock
        End Sub

        Private Sub CopyOpenXmlSheetContent(sheetName As String, destination As OpenXmlExcelDataOperations,
                                            targetSheetName As String, copyOption As CopySheetOption, formulaMode As CopySheetContentFormulaMode,
                                            sheetNameMap As IReadOnlyDictionary(Of String, String))
            Dim source = GetWorksheetPart(sheetName)

            Dim existing = destination.WorkbookSheets().Find(Function(sheet) String.Equals(sheet.Name.Value, targetSheetName, StringComparison.OrdinalIgnoreCase))
            Select Case copyOption
                Case CopySheetOption.TargetSheetMustNotExist
                    If existing IsNot Nothing Then Throw New InvalidOperationException("The destination worksheet already exists.")
                Case CopySheetOption.TargetSheetMustExist
                    If existing Is Nothing Then Throw New InvalidOperationException("The destination worksheet is missing.")
                Case CopySheetOption.TargetSheetMightExist
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(copyOption))
            End Select

            If existing Is Nothing Then
                destination.ValidateSheetLifecycle()
            Else
                destination.ValidateCellLayoutEdit(destination.GetWorksheetPart(existing.Name.Value), Nothing, "Replacing worksheet content",
                                                   replaceConditionalFormatting:=True)
            End If
            ValidateCopyWorkbookStyles(destination)
            Dim links As New SheetTransferLinks(destination)
            Dim rewriteContentFormula As Func(Of String, String)
            Dim importNames As Func(Of List(Of DefinedName)) = Nothing
            If sheetNameMap IsNot Nothing Then
                rewriteContentFormula = PrepareContentFormulaRebinding(sheetName, destination, targetSheetName, sheetNameMap, links)
            ElseIf formulaMode = CopySheetContentFormulaMode.PreserveFormulas Then
                rewriteContentFormula = Function(formula) RemapCopiedContentLinks(formula, links)
            Else
                Dim plan = PrepareExcelCompatibleContentCopy(sheetName, destination, targetSheetName, existing, links)
                rewriteContentFormula = plan.Rewrite
                importNames = plan.ImportNames
            End If
            Dim worksheet = PrepareWorksheetCopy(source, sheetName, CopyWorksheetFormulaMode.PreserveFormulas, Nothing, move:=False,
                                                observeName:=Nothing, rewriteContentFormula:=rewriteContentFormula)
            Dim copiedNames = importNames?.Invoke()

            Using changes As New StagedWorkbookChanges()
                changes.Add(destination,
                    Sub(book)
                        TransferWorksheetStyles(book, {worksheet})
                        If WorkbookPart.ThemePart IsNot Nothing AndAlso book.ThemePart Is Nothing Then book.AddPart(WorkbookPart.ThemePart)
                        Dim part As WorksheetPart
                        If existing Is Nothing Then
                            part = book.AddNewPart(Of WorksheetPart)()
                            part.Worksheet = New Worksheet(New SheetData())
                            Dim sheets = book.Workbook.Sheets
                            Dim id = sheets.Elements(Of Sheet)().Select(Function(item) item.SheetId.Value).DefaultIfEmpty(0UI).Max() + 1UI
                            sheets.AppendChild(New Sheet With {.Id = book.GetIdOfPart(part), .Name = targetSheetName, .SheetId = id})
                        Else
                            part = DirectCast(book.GetPartById(existing.Id.Value), WorksheetPart)
                        End If
                        Dim target = part.Worksheet
                        target.ReplaceChild(worksheet.GetFirstChild(Of SheetData)().CloneNode(True), GetSheetData(part))
                        target.SheetDimension = If(worksheet.SheetDimension Is Nothing, Nothing, DirectCast(worksheet.SheetDimension.CloneNode(True), SheetDimension))
                        target.RemoveAllChildren(Of Columns)()
                        For Each columns In worksheet.Elements(Of Columns)()
                            target.InsertBefore(columns.CloneNode(True), GetSheetData(part))
                        Next
                        target.RemoveAllChildren(Of MergeCollection)()
                        Dim merges = worksheet.GetFirstChild(Of MergeCollection)()
                        If merges IsNot Nothing Then target.AddChild(merges.CloneNode(True))
                        For Each formatting In WorksheetConditionalFormattingContainers(target).ToArray()
                            formatting.Remove()
                        Next
                        For Each formatting In WorksheetConditionalFormattingContainers(worksheet)
                            target.AddChild(formatting.CloneNode(True))
                        Next
                        CopyWorksheetNotes(source, part)
                        If copiedNames IsNot Nothing Then InstallTransferredNames(book.Workbook, copiedNames, CopyWorksheetFormulaMode.PreserveFormulas)
                        links.ApplyTo(book)
                        SaveWorksheet(target, part)
                    End Sub)
                changes.Apply()
            End Using
        End Sub

        Private Function PrepareContentFormulaRebinding(sheetName As String, destination As OpenXmlExcelDataOperations,
                                                        targetSheetName As String, sheetNameMap As IReadOnlyDictionary(Of String, String),
                                                        links As SheetTransferLinks) As Func(Of String, String)
            Dim mapped As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            Dim sourceNames As New HashSet(Of String)(WorkSheetNames(), StringComparer.OrdinalIgnoreCase)
            For Each entry In sheetNameMap
                If Not sourceNames.Contains(entry.Key) Then Throw New ArgumentException($"Source worksheet '{entry.Key}' is missing.", NameOf(sheetNameMap))
                ValidateNewWorksheetName(entry.Value, NameOf(sheetNameMap))
                If mapped.ContainsKey(entry.Key) Then Throw New ArgumentException($"Source worksheet '{entry.Key}' has more than one mapping.", NameOf(sheetNameMap))
                mapped.Add(entry.Key, entry.Value)
            Next
            Dim mappedTarget As String = Nothing
            If mapped.TryGetValue(sheetName, mappedTarget) AndAlso Not String.Equals(mappedTarget, targetSheetName, StringComparison.OrdinalIgnoreCase) Then
                Throw New ArgumentException("The mapping for the copied worksheet must agree with the destination worksheet name.", NameOf(sheetNameMap))
            End If
            mapped(sheetName) = targetSheetName

            Dim bindLocal As Func(Of String, String) =
                Function(sourceName)
                    Dim targetName As String = Nothing
                    If Not mapped.TryGetValue(sourceName, targetName) Then
                        Throw New NotSupportedException($"Supply a destination mapping for referenced worksheet '{sourceName}'.")
                    End If
                    Return FormatSheetName(targetName)
                End Function
            Dim bindQualifier As Func(Of String, String, String) =
                Function(referencedName, originalQualifier)
                    If Not referencedName.StartsWith("[", StringComparison.Ordinal) Then Return bindLocal(referencedName)
                    Dim external = ReadTransferExternalReference(referencedName)
                    If MatchesTransferPath(external.Path) Then Return bindLocal(external.Sheet)
                    If destination.MatchesTransferPath(external.Path) Then Return FormatSheetName(external.Sheet)
                    Return links.ReferenceTo(external.Path, external.SheetNames, external.Sheet, TransferExternalBook(WorkbookPart, external.Index))
                End Function
            Dim workbookNames As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For Each book In {WorkbookPart.Workbook, destination.WorkbookPart.Workbook}
                If book.DefinedNames Is Nothing Then Continue For
                workbookNames.UnionWith(book.DefinedNames.Elements(Of DefinedName)().Select(Function(definition) definition.Name.Value))
            Next
            Dim validateName As Action(Of String, String) =
                Sub(identifier, qualifier)
                    If qualifier Is Nothing AndAlso (String.Equals(identifier, "TRUE", StringComparison.OrdinalIgnoreCase) OrElse
                        String.Equals(identifier, "FALSE", StringComparison.OrdinalIgnoreCase)) Then Return
                    Throw UnsupportedOperation("Mapping a formula that contains a defined-name operand")
                End Sub
            Dim validateFunction As Action(Of String, String) =
                Sub(identifier, qualifier)
                    If qualifier IsNot Nothing OrElse workbookNames.Contains(identifier) Then
                        Throw UnsupportedOperation("Mapping a formula that calls a defined name")
                    End If
                    If String.Equals(identifier, "INDIRECT", StringComparison.OrdinalIgnoreCase) OrElse
                       String.Equals(identifier, "_xlfn.INDIRECT", StringComparison.OrdinalIgnoreCase) Then
                        Throw UnsupportedOperation("Mapping a formula that uses INDIRECT")
                    End If
                End Sub
            Return Function(formula) If(String.IsNullOrEmpty(formula), formula,
                RewriteFormula(formula, sheetName, sheetName, Nothing, Nothing, False, rewriteSheetQualifier:=bindQualifier,
                               observeName:=validateName, validateInvokedName:=validateFunction))
        End Function

        Private Function RemapCopiedContentLinks(value As String, links As SheetTransferLinks) As String
            If String.IsNullOrEmpty(value) OrElse Not value.Contains("["c) Then Return value

            Dim result As StringBuilder = Nothing
            Dim position = 0
            Dim copiedThrough = 0
            While position < value.Length
                Dim literal = FormulaString.Match(value, position)
                If literal.Success Then
                    position += literal.Length
                    Continue While
                End If
                If ExternalContentName.Match(value, position).Success Then
                    Throw UnsupportedOperation("Copying an external workbook defined name")
                End If
                Dim qualifier = FormulaSheet.Match(value, position)
                If qualifier.Success Then
                    If qualifier.Groups("name").Value.Contains("["c) Then
                        Dim isExternal As Boolean
                        Dim name = SheetNameFromToken(WorkbookPart, qualifier, isExternal)
                        Dim external = ReadTransferExternalReference(name)
                        If result Is Nothing Then result = New StringBuilder(value.Length)
                        result.Append(value, copiedThrough, position - copiedThrough)
                        result.Append(links.ReferenceTo(external.Path, external.SheetNames, external.Sheet,
                                                        TransferExternalBook(WorkbookPart, external.Index)))
                        copiedThrough = position + qualifier.Length
                    End If
                    position += qualifier.Length
                ElseIf value(position) = "["c Then
                    position = ReadTableSelector(value, position)
                Else
                    position += 1
                End If
            End While
            If result Is Nothing Then Return value
            Return result.Append(value, copiedThrough, value.Length - copiedThrough).ToString()
        End Function

    End Class

End Namespace
