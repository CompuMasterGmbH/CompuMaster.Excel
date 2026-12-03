Imports System.Xml
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the classic data validation rules stored in a worksheet.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Detached rules in worksheet order.</returns>
        ''' <remarks>Excel extensions are retained in the workbook and excluded from this collection.</remarks>
        Public Function GetDataValidations(sheetName As String) As IReadOnlyList(Of ExcelDataValidationRule)
            Using LockWorkbookOperation()
                Dim rules = GetWorksheetPart(sheetName).Worksheet.GetFirstChild(Of DataValidations)()
                If rules Is Nothing Then Return Array.Empty(Of ExcelDataValidationRule)()
                Return Array.AsReadOnly(rules.Elements(Of DataValidation)().Select(AddressOf ReadDataValidation).ToArray())
            End Using
        End Function

        ''' <summary>Creates or replaces a validation rule for the supplied range.</summary>
        ''' <param name="range">Destination worksheet and range.</param>
        ''' <param name="rule">Validation rule or null to remove an existing rule for the same range.</param>
        ''' <remarks>A rule that covers a different set of cells is retained. The API writes worksheet metadata for Excel to apply.</remarks>
        Public Sub SetDataValidation(range As ExcelRange, rule As ExcelDataValidationRule)
            ValidateFormattingRange(range)
            SetClassicDataValidation(range.SheetName, WorksheetRuleAddress(range), rule)
        End Sub

        Private Sub SetClassicDataValidation(sheetName As String, address As String, rule As ExcelDataValidationRule)
            Dim replacement = If(rule Is Nothing, Nothing, CreateDataValidation(address, rule))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim rules = part.Worksheet.GetFirstChild(Of DataValidations)()
                Dim existing = rules?.Elements(Of DataValidation)().FirstOrDefault(
                    Function(item) String.Equals(item.SequenceOfReferences?.InnerText, address, StringComparison.OrdinalIgnoreCase))
                If replacement Is Nothing AndAlso existing Is Nothing Then Return
                If rules Is Nothing Then
                    rules = New DataValidations()
                    part.Worksheet.AddChild(rules)
                End If
                If existing IsNot Nothing Then
                    If replacement IsNot Nothing Then
                        replacement.ErrorStyle = existing.ErrorStyle
                        replacement.ImeMode = existing.ImeMode
                        rules.ReplaceChild(replacement, existing)
                    Else
                        existing.Remove()
                    End If
                Else
                    rules.AppendChild(replacement)
                End If
                If rules.HasChildren Then
                    rules.Count = CUInt(rules.ChildElements.Count)
                Else
                    rules.Remove()
                End If
                _changedSheets.Add(part)
            End Using
        End Sub

        Private Shared Function CreateDataValidation(address As String, rule As ExcelDataValidationRule) As DataValidation
            If Not [Enum].IsDefined(GetType(ExcelValidationType), rule.Type) OrElse Not [Enum].IsDefined(GetType(ExcelRuleOperator), rule.Comparison) Then
                Throw New ArgumentException("Expected a valid validation type and comparison.", NameOf(rule))
            End If
            Dim comparison = rule.Type <> ExcelValidationType.None AndAlso rule.Type <> ExcelValidationType.List AndAlso rule.Type <> ExcelValidationType.Custom
            Dim needsSecond = comparison AndAlso (rule.Comparison = ExcelRuleOperator.Between OrElse rule.Comparison = ExcelRuleOperator.NotBetween)
            Dim first = OptionalStoredRuleFormula(rule.Formula1)
            Dim second = OptionalStoredRuleFormula(rule.Formula2)
            If (rule.Type <> ExcelValidationType.None AndAlso first Is Nothing) OrElse (needsSecond AndAlso second Is Nothing) Then
                Throw New ArgumentException("The selected validation rule requires formula operands.", NameOf(rule))
            End If
            Dim replacement As New DataValidation With {
                .SequenceOfReferences = New ListValue(Of StringValue) With {.InnerText = address},
                .Type = New DataValidationValues(ExcelStyleToken(rule.Type.ToString())),
                .AllowBlank = rule.AllowBlank,
                .ShowInputMessage = rule.ShowPrompt,
                .ShowErrorMessage = rule.ShowError,
                .PromptTitle = FitRuleText(rule.PromptTitle, 32),
                .Prompt = FitRuleText(rule.Prompt, 255),
                .ErrorTitle = FitRuleText(rule.ErrorTitle, 32),
                .Error = FitRuleText(rule.ErrorMessage, 225)
            }
            If comparison Then replacement.Operator = New DataValidationOperatorValues(ExcelStyleToken(rule.Comparison.ToString()))
            If rule.Type = ExcelValidationType.List Then replacement.ShowDropDown = Not rule.ShowDropdown
            If rule.Type <> ExcelValidationType.None Then replacement.Formula1 = New Formula1(first)
            If needsSecond Then replacement.Formula2 = New Formula2(second)
            Return replacement
        End Function

        Private Shared Function ReadDataValidation(rule As DataValidation) As ExcelDataValidationRule
            Return New ExcelDataValidationRule With {
                .AppliesTo = rule.SequenceOfReferences?.InnerText,
                .Type = If(ParseStyleEnum(Of ExcelValidationType)(rule.Type?.InnerText), ExcelValidationType.None),
                .Comparison = If(ParseStyleEnum(Of ExcelRuleOperator)(rule.Operator?.InnerText), ExcelRuleOperator.Between),
                .AllowBlank = If(rule.AllowBlank?.Value, False),
                .ShowDropdown = Not If(rule.ShowDropDown?.Value, False),
                .ShowPrompt = If(rule.ShowInputMessage?.Value, False),
                .ShowError = If(rule.ShowErrorMessage?.Value, False),
                .Formula1 = rule.Formula1?.Text,
                .Formula2 = rule.Formula2?.Text,
                .PromptTitle = rule.PromptTitle?.Value,
                .Prompt = rule.Prompt?.Value,
                .ErrorTitle = rule.ErrorTitle?.Value,
                .ErrorMessage = rule.Error?.Value
            }
        End Function

        ''' <summary>Reads workbook-scoped and worksheet-scoped defined names.</summary>
        ''' <returns>Detached definitions, including hidden names and print settings stored as names.</returns>
        Public Function GetDefinedNames() As IReadOnlyList(Of ExcelDefinedName)
            Using LockWorkbookOperation()
                Dim workbook = WorkbookPart.Workbook
                If workbook.DefinedNames Is Nothing Then Return Array.Empty(Of ExcelDefinedName)()
                Dim sheets = workbook.Sheets.Elements(Of Sheet)().ToArray()
                Return Array.AsReadOnly(workbook.DefinedNames.Elements(Of DefinedName)().Select(
                    Function(item) New ExcelDefinedName(item.Name.Value, item.Text,
                        If(item.LocalSheetId Is Nothing, Nothing, sheets(CInt(item.LocalSheetId.Value)).Name.Value),
                        If(item.Hidden?.Value, False))).ToArray())
            End Using
        End Function

        ''' <summary>Creates or updates a workbook-scoped or worksheet-scoped name.</summary>
        ''' <param name="definition">The name, scope, and Excel expression to save.</param>
        ''' <remarks>Print areas and other reserved Excel names require their dedicated operation.</remarks>
        Public Sub SetDefinedName(definition As ExcelDefinedName)
            If definition Is Nothing Then Throw New ArgumentNullException(NameOf(definition))
            ValidateEditableDefinedName(definition.Name)
            Dim formula = OptionalStoredRuleFormula(definition.Formula)
            If formula Is Nothing Then Throw New ArgumentException("A name requires an Excel reference or formula.", NameOf(definition))
            Using LockWorkbookOperation()
                Dim workbook = WorkbookPart.Workbook
                Dim scope = GetDefinedNameScope(workbook, definition.ScopeSheet)
                Dim existing = FindScopedName(workbook, definition.Name, scope)
                If existing Is Nothing Then
                    If workbook.DefinedNames Is Nothing Then workbook.DefinedNames = New DefinedNames()
                    existing = New DefinedName With {.Name = definition.Name}
                    If scope.HasValue Then existing.LocalSheetId = scope.Value
                    workbook.DefinedNames.AppendChild(existing)
                End If
                existing.Text = formula
                existing.Hidden = definition.Hidden
                DefinedNamesChanged()
            End Using
        End Sub

        ''' <summary>Removes a defined name from its exact scope.</summary>
        ''' <param name="name">The name to remove.</param>
        ''' <param name="scopeSheet">The worksheet scope, or null for workbook scope.</param>
        ''' <returns>True when the name existed.</returns>
        Public Function RemoveDefinedName(name As String, Optional scopeSheet As String = Nothing) As Boolean
            ValidateEditableDefinedName(name)
            Using LockWorkbookOperation()
                Dim workbook = WorkbookPart.Workbook
                Dim existing = FindScopedName(workbook, name, GetDefinedNameScope(workbook, scopeSheet))
                If existing Is Nothing Then Return False
                existing.Remove()
                If Not workbook.DefinedNames.HasChildren Then workbook.DefinedNames.Remove()
                DefinedNamesChanged()
                Return True
            End Using
        End Function

        Private Shared Sub ValidateEditableDefinedName(name As String)
            If String.IsNullOrEmpty(name) OrElse name.Length > 255 OrElse Not IsValidDefinedNameToken(name) OrElse
                name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) OrElse name.Equals("R", StringComparison.OrdinalIgnoreCase) OrElse
                name.Equals("C", StringComparison.OrdinalIgnoreCase) OrElse
                System.Text.RegularExpressions.Regex.IsMatch(name, "^R(?:[0-9]+)?C(?:[0-9]+)?$", System.Text.RegularExpressions.RegexOptions.IgnoreCase) OrElse
                System.Text.RegularExpressions.Regex.IsMatch(name, "^[A-Za-z]{1,3}[1-9][0-9]{0,6}$") Then Throw New ArgumentException("Expected an editable Excel name.", NameOf(name))
        End Sub

        Private Shared Function GetDefinedNameScope(workbook As Workbook, sheetName As String) As UInteger?
            If sheetName Is Nothing Then Return Nothing
            Dim sheets = workbook.Sheets.Elements(Of Sheet)().ToArray()
            Dim index = Array.FindIndex(sheets, Function(item) String.Equals(item.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase))
            If index < 0 Then Throw New ArgumentException("Unknown worksheet scope.", NameOf(sheetName))
            Return CUInt(index)
        End Function

        Private Shared Function FindScopedName(workbook As Workbook, name As String, scope As UInteger?) As DefinedName
            Return workbook.DefinedNames?.Elements(Of DefinedName)().FirstOrDefault(
                Function(item) Nullable.Equals(item.LocalSheetId?.Value, scope) AndAlso String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase))
        End Function

        Private Sub DefinedNamesChanged()
            _workbookChanged = True
            _calculationChainInvalid = True
            _completeDependencyRevision = Nothing
            RecalculationRequired = True
        End Sub

        Private Shared Function WorksheetRuleAddress(range As ExcelRange) As String
            Dim first = ExcelCell.LocalCellAddress(range.AddressStart.RowIndex, range.AddressStart.ColumnIndex)
            Dim last = ExcelCell.LocalCellAddress(range.AddressEnd.RowIndex, range.AddressEnd.ColumnIndex)
            Return If(first = last, first, first & ":" & last)
        End Function

        Private Shared Function OptionalStoredRuleFormula(formula As String) As String
            If String.IsNullOrWhiteSpace(formula) Then Return Nothing
            If formula.StartsWith("=", StringComparison.Ordinal) Then formula = formula.Substring(1)
            If String.IsNullOrWhiteSpace(formula) Then Return Nothing
            XmlConvert.VerifyXmlChars(formula)
            Return formula
        End Function

        Private Shared Function FitRuleText(value As String, maximum As Integer) As String
            If value IsNot Nothing Then
                If value.Length > maximum Then Throw New ArgumentException("A worksheet rule message exceeds its Excel length limit.", NameOf(value))
                XmlConvert.VerifyXmlChars(value)
            End If
            Return value
        End Function

    End Class

End Namespace
