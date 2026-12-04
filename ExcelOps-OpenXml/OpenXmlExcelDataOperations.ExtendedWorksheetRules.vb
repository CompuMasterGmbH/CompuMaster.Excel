Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet
Imports X14 = DocumentFormat.OpenXml.Office2010.Excel
Imports OfficeExcel = DocumentFormat.OpenXml.Office.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const ExtendedValidationUri As String = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"
        Private Const WorksheetRevisionNamespace As String = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"

        ''' <summary>Reads extended data-validation rules from a worksheet.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Detached rules in worksheet order. Classic rules are available through <see cref="GetDataValidations"/>.</returns>
        Public Function GetExtendedDataValidations(sheetName As String) As IReadOnlyList(Of ExcelDataValidationRule)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName).Worksheet
                Return Array.AsReadOnly(worksheet.Descendants(Of X14.DataValidation)().Select(AddressOf ReadExtendedDataValidation).ToArray())
            End Using
        End Function

        ''' <summary>Creates, replaces, or removes a validation rule for a set of worksheet areas.</summary>
        ''' <param name="areas">Ordered, nonoverlapping areas on a single worksheet. Relative formulas use the first area's upper-left cell.</param>
        ''' <param name="rule">Validation rule or null to remove the rule for the same ordered areas.</param>
        ''' <param name="useExtendedStorage">Uses Excel 2010 or later storage, including direct list references to a different sheet.</param>
        ''' <remarks>Edits rules whose stored areas match exactly and rejects overlapping rules. The worksheet stores validation for Excel to apply.</remarks>
        Public Sub SetDataValidationForAreas(areas As IReadOnlyList(Of ExcelRange), rule As ExcelDataValidationRule,
                                             Optional useExtendedStorage As Boolean = False)
            Dim ranges = ValidateWorksheetRuleAreas(areas)
            Dim sheetName = ranges(0).SheetName
            Dim addresses = ranges.Select(AddressOf WorksheetRuleAddress).ToArray()
            Dim address = String.Join(" ", addresses)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim sheet = part.Worksheet
                If If(sheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Changing validation in a protected worksheet")

                Dim classicMatch As DataValidation = Nothing
                Dim extendedMatch As X14.DataValidation = Nothing
                For Each classic In sheet.Descendants(Of DataValidation)()
                    If ValidateRuleOverlap(sheetName, classic.SequenceOfReferences?.InnerText, ranges, addresses) Then
                        If classicMatch IsNot Nothing Then Throw UnsupportedOperation("Editing duplicate validation rules")
                        classicMatch = classic
                    End If
                Next
                For Each extended In sheet.Descendants(Of X14.DataValidation)()
                    If ValidateRuleOverlap(sheetName, extended.ReferenceSequence?.Text, ranges, addresses) Then
                        If extendedMatch IsNot Nothing Then Throw UnsupportedOperation("Editing duplicate validation rules")
                        extendedMatch = extended
                    End If
                Next
                If (useExtendedStorage AndAlso classicMatch IsNot Nothing) OrElse (Not useExtendedStorage AndAlso extendedMatch IsNot Nothing) Then
                    Throw UnsupportedOperation("Changing the storage format of an existing validation rule")
                End If

                If useExtendedStorage Then
                    SetExtendedDataValidation(sheet, address, rule, extendedMatch)
                    _changedSheets.Add(part)
                Else
                    SetClassicDataValidation(sheetName, If(classicMatch?.SequenceOfReferences?.InnerText, address), rule)
                End If
            End Using
        End Sub

        ''' <summary>Moves a conditional-formatting rule to a position in the worksheet priority order.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="priority">Current stored priority of the rule.</param>
        ''' <param name="position">One-based position among all classic and independent extended rules. Position one runs first.</param>
        ''' <remarks>Renumbers the worksheet rules in their new order. Excel data bar extensions follow the linked classic rule.</remarks>
        Public Sub MoveConditionalFormattingRule(sheetName As String, priority As Integer, position As Integer)
            If priority < 1 Then Throw New ArgumentOutOfRangeException(NameOf(priority))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim sheet = part.Worksheet
                If If(sheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Reordering rules in a protected worksheet")
                Dim rules As New List(Of (Priority As Integer, Assign As Action(Of Integer)))
                For Each classic In sheet.Descendants(Of ConditionalFormattingRule)()
                    rules.Add((If(classic.Priority?.Value, 0), Sub(value) classic.Priority = value))
                Next
                For Each extended In sheet.Descendants(Of X14.ConditionalFormattingRule)()
                    If extended.Priority IsNot Nothing Then rules.Add((extended.Priority.Value, Sub(value) extended.Priority = value))
                Next
                If position < 1 OrElse position > rules.Count Then Throw New ArgumentOutOfRangeException(NameOf(position))
                If rules.Any(Function(rule) rule.Priority < 1) OrElse rules.Select(Function(rule) rule.Priority).Distinct().Count() <> rules.Count Then
                    Throw UnsupportedOperation("Reordering missing or duplicate conditional-formatting priorities")
                End If
                rules = rules.OrderBy(Function(rule) rule.Priority).ToList()
                Dim index = rules.FindIndex(Function(rule) rule.Priority = priority)
                If index < 0 Then Throw New ArgumentOutOfRangeException(NameOf(priority))
                Dim moved = rules(index)
                rules.RemoveAt(index)
                rules.Insert(position - 1, moved)
                For orderedIndex = 0 To rules.Count - 1
                    rules(orderedIndex).Assign(orderedIndex + 1)
                Next
                _changedSheets.Add(part)
            End Using
        End Sub

        Private Shared Function ValidateWorksheetRuleAreas(areas As IReadOnlyList(Of ExcelRange)) As ExcelRange()
            If areas Is Nothing Then Throw New ArgumentNullException(NameOf(areas))
            Dim ranges = areas.ToArray()
            If ranges.Length = 0 Then Throw New ArgumentException("Expected one or more areas.", NameOf(areas))
            For index = 0 To ranges.Length - 1
                Dim current = ranges(index)
                ValidateFormattingRange(current)
                If Not String.Equals(current.SheetName, ranges(0).SheetName, StringComparison.OrdinalIgnoreCase) OrElse
                   ranges.Take(index).Any(Function(previous) IntersectsRange(previous, current)) Then
                    Throw New ArgumentException("Expected nonoverlapping areas on a single worksheet.", NameOf(areas))
                End If
            Next
            Return ranges
        End Function

        Private Function ValidateRuleOverlap(sheetName As String, reference As String, ranges As ExcelRange(), addresses As String()) As Boolean
            Dim existing = SelectionRuleAreas(sheetName, reference)
            If existing.Select(AddressOf WorksheetRuleAddress).SequenceEqual(addresses, StringComparer.OrdinalIgnoreCase) Then Return True
            If ranges.Any(Function(area) existing.Any(Function(other) IntersectsRange(area, other))) Then
                Throw UnsupportedOperation("Editing areas overlapping a different validation rule")
            End If
            Return False
        End Function

        Private Shared Function ReadExtendedDataValidation(rule As X14.DataValidation) As ExcelDataValidationRule
            Return New ExcelDataValidationRule With {
                .AppliesTo = rule.ReferenceSequence?.Text,
                .Type = If(ParseStyleEnum(Of ExcelValidationType)(rule.Type?.InnerText), ExcelValidationType.None),
                .Comparison = If(ParseStyleEnum(Of ExcelRuleOperator)(rule.Operator?.InnerText), ExcelRuleOperator.Between),
                .AllowBlank = If(rule.AllowBlank?.Value, False),
                .ShowDropdown = Not If(rule.ShowDropDown?.Value, False),
                .ShowPrompt = If(rule.ShowInputMessage?.Value, False),
                .ShowError = If(rule.ShowErrorMessage?.Value, False),
                .Formula1 = rule.DataValidationForumla1?.GetFirstChild(Of OfficeExcel.Formula)()?.Text,
                .Formula2 = rule.DataValidationForumla2?.GetFirstChild(Of OfficeExcel.Formula)()?.Text,
                .PromptTitle = rule.PromptTitle?.Value,
                .Prompt = rule.Prompt?.Value,
                .ErrorTitle = rule.ErrorTitle?.Value,
                .ErrorMessage = rule.Error?.Value
            }
        End Function

        Private Sub SetExtendedDataValidation(sheet As Worksheet, address As String, rule As ExcelDataValidationRule,
                                                      existing As X14.DataValidation)
            If rule Is Nothing AndAlso existing Is Nothing Then Return
            Dim group = If(TryCast(existing?.Parent, X14.DataValidations), sheet.Descendants(Of X14.DataValidations)().SingleOrDefault())
            If rule Is Nothing Then
                existing.Remove()
                If group.HasChildren Then
                    group.Count = CUInt(group.Elements(Of X14.DataValidation)().Count())
                Else
                    Dim extension = group.Parent
                    group.Remove()
                    If Not extension.HasChildren Then
                        Dim extensions = extension.Parent
                        extension.Remove()
                        If Not extensions.HasChildren Then extensions.Remove()
                    End If
                End If
                Return
            End If

            Dim classic = CreateDataValidation(address, rule)
            Dim replacement = If(DirectCast(existing?.CloneNode(False), X14.DataValidation), New X14.DataValidation())
            If existing IsNot Nothing Then
                If existing.ChildElements.Any(Function(child) Not TypeOf child Is X14.DataValidationForumla1 AndAlso
                   Not TypeOf child Is X14.DataValidationForumla2 AndAlso Not TypeOf child Is OfficeExcel.ReferenceSequence) Then
                    Throw UnsupportedOperation("Replacing validation with additional extension content")
                End If
                For Each name In {"type", "operator", "allowBlank", "showDropDown", "showInputMessage", "showErrorMessage",
                                  "promptTitle", "prompt", "errorTitle", "error"}
                    replacement.RemoveAttribute(name, "")
                Next
            Else
                replacement.AddNamespaceDeclaration("xr", WorksheetRevisionNamespace)
                replacement.MCAttributes = New MarkupCompatibilityAttributes With {.Ignorable = "xr"}
                replacement.SetAttribute(New OpenXmlAttribute("xr", "uid", WorksheetRevisionNamespace, Guid.NewGuid().ToString("B").ToUpperInvariant()))
            End If
            replacement.SetAttributes(classic.GetAttributes().Where(Function(attribute) attribute.LocalName <> "sqref"))
            If classic.Formula1 IsNot Nothing Then replacement.DataValidationForumla1 = New X14.DataValidationForumla1(New OfficeExcel.Formula(classic.Formula1.Text))
            If classic.Formula2 IsNot Nothing Then replacement.DataValidationForumla2 = New X14.DataValidationForumla2(New OfficeExcel.Formula(classic.Formula2.Text))
            replacement.ReferenceSequence = New OfficeExcel.ReferenceSequence(address)

            If group Is Nothing Then
                Dim extensions = sheet.GetFirstChild(Of WorksheetExtensionList)()
                If extensions Is Nothing Then extensions = sheet.AppendChild(New WorksheetExtensionList())
                group = New X14.DataValidations()
                extensions.AppendChild(New WorksheetExtension(group) With {.Uri = ExtendedValidationUri})
            End If
            If existing Is Nothing Then
                group.AppendChild(replacement)
            Else
                group.ReplaceChild(replacement, existing)
            End If
            group.Count = CUInt(group.Elements(Of X14.DataValidation)().Count())
        End Sub

    End Class

End Namespace
