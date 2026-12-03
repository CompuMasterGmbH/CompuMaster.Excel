Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the actions permitted by worksheet protection.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Allowed actions, or null when the worksheet is unprotected.</returns>
        Public Function GetWorksheetAllowedActions(sheetName As String) As ExcelWorksheetAllowedActions?
            Using LockWorkbookOperation()
                Dim protection = GetWorksheetPart(sheetName).Worksheet.GetFirstChild(Of SheetProtection)()
                If Not If(protection?.Sheet?.Value, False) Then Return Nothing
                Dim flags = ExcelWorksheetAllowedActions.None
                If Not If(protection.SelectLockedCells?.Value, False) Then flags = flags Or ExcelWorksheetAllowedActions.SelectLockedCells
                If Not If(protection.SelectUnlockedCells?.Value, False) Then flags = flags Or ExcelWorksheetAllowedActions.SelectUnlockedCells
                If Not If(protection.FormatCells?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.FormatCells
                If Not If(protection.FormatColumns?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.FormatColumns
                If Not If(protection.FormatRows?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.FormatRows
                If Not If(protection.InsertColumns?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.InsertColumns
                If Not If(protection.InsertRows?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.InsertRows
                If Not If(protection.InsertHyperlinks?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.InsertHyperlinks
                If Not If(protection.DeleteColumns?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.DeleteColumns
                If Not If(protection.DeleteRows?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.DeleteRows
                If Not If(protection.Sort?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.Sort
                If Not If(protection.AutoFilter?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.AutoFilter
                If Not If(protection.PivotTables?.Value, True) Then flags = flags Or ExcelWorksheetAllowedActions.PivotTables
                If Not If(protection.Objects?.Value, False) Then flags = flags Or ExcelWorksheetAllowedActions.EditObjects
                If Not If(protection.Scenarios?.Value, False) Then flags = flags Or ExcelWorksheetAllowedActions.EditScenarios
                Return flags
            End Using
        End Function

        ''' <summary>Protects a worksheet and allows the selected actions.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="actions">Actions to allow while the sheet is protected.</param>
        ''' <remarks>Retains the existing locked and unlocked cell styles. A worksheet with an existing password must be unlocked in Excel before its permissions can be changed.</remarks>
        Public Sub SetWorksheetAllowedActions(sheetName As String, actions As ExcelWorksheetAllowedActions)
            Const all = (CInt(ExcelWorksheetAllowedActions.EditScenarios) << 1) - 1
            If (CInt(actions) And Not all) <> 0 Then Throw New ArgumentOutOfRangeException(NameOf(actions))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim protection = part.Worksheet.GetFirstChild(Of SheetProtection)()
                If protection IsNot Nothing AndAlso (protection.Password IsNot Nothing OrElse protection.HashValue IsNot Nothing) Then
                    Throw UnsupportedOperation("Changing permissions on a password-protected worksheet")
                End If
                If protection Is Nothing Then
                    protection = New SheetProtection()
                    part.Worksheet.AddChild(protection)
                End If
                protection.Sheet = True
                protection.SelectLockedCells = Not actions.HasFlag(ExcelWorksheetAllowedActions.SelectLockedCells)
                protection.SelectUnlockedCells = Not actions.HasFlag(ExcelWorksheetAllowedActions.SelectUnlockedCells)
                protection.FormatCells = Not actions.HasFlag(ExcelWorksheetAllowedActions.FormatCells)
                protection.FormatColumns = Not actions.HasFlag(ExcelWorksheetAllowedActions.FormatColumns)
                protection.FormatRows = Not actions.HasFlag(ExcelWorksheetAllowedActions.FormatRows)
                protection.InsertColumns = Not actions.HasFlag(ExcelWorksheetAllowedActions.InsertColumns)
                protection.InsertRows = Not actions.HasFlag(ExcelWorksheetAllowedActions.InsertRows)
                protection.InsertHyperlinks = Not actions.HasFlag(ExcelWorksheetAllowedActions.InsertHyperlinks)
                protection.DeleteColumns = Not actions.HasFlag(ExcelWorksheetAllowedActions.DeleteColumns)
                protection.DeleteRows = Not actions.HasFlag(ExcelWorksheetAllowedActions.DeleteRows)
                protection.Sort = Not actions.HasFlag(ExcelWorksheetAllowedActions.Sort)
                protection.AutoFilter = Not actions.HasFlag(ExcelWorksheetAllowedActions.AutoFilter)
                protection.PivotTables = Not actions.HasFlag(ExcelWorksheetAllowedActions.PivotTables)
                protection.Objects = Not actions.HasFlag(ExcelWorksheetAllowedActions.EditObjects)
                protection.Scenarios = Not actions.HasFlag(ExcelWorksheetAllowedActions.EditScenarios)
                _changedSheets.Add(part)
            End Using
        End Sub

        ''' <summary>Reads the workbook's saved structure and window protection flags.</summary>
        ''' <returns>Whether Excel locks the workbook structure and window layout.</returns>
        Public Function GetWorkbookProtection() As (StructureLocked As Boolean, WindowsLocked As Boolean)
            Using LockWorkbookOperation()
                Dim protection = WorkbookPart.Workbook.WorkbookProtection
                Return (If(protection?.LockStructure?.Value, False), If(protection?.LockWindows?.Value, False))
            End Using
        End Function

        ''' <summary>Changes password-free protection of the workbook structure or window layout.</summary>
        ''' <param name="structureLocked">Whether to lock worksheet structure, or null to retain the current setting.</param>
        ''' <param name="windowsLocked">Whether to lock workbook windows in Excel versions that honor the flag, or null to retain the current setting.</param>
        Public Sub SetWorkbookProtection(Optional structureLocked As Boolean? = Nothing, Optional windowsLocked As Boolean? = Nothing)
            If Not structureLocked.HasValue AndAlso Not windowsLocked.HasValue Then Return
            Using LockWorkbookOperation()
                Dim book = WorkbookPart.Workbook
                Dim protection = book.WorkbookProtection
                If protection IsNot Nothing AndAlso protection.GetAttributes().Any(
                    Function(attribute) attribute.LocalName.Equals("workbookPassword", StringComparison.OrdinalIgnoreCase) OrElse
                        attribute.LocalName.Equals("workbookHashValue", StringComparison.OrdinalIgnoreCase)) Then
                    Throw UnsupportedOperation("Changing password-protected workbook protection")
                End If
                If protection Is Nothing Then
                    protection = New WorkbookProtection()
                    book.WorkbookProtection = protection
                End If
                If structureLocked.HasValue Then protection.LockStructure = structureLocked.Value
                If windowsLocked.HasValue Then protection.LockWindows = windowsLocked.Value
                _workbookChanged = True
            End Using
        End Sub

        ''' <summary>Reads the worksheet's classic editable range definitions.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Detached names, A1 ranges and whether a definition requires a password or identity.</returns>
        Public Function GetWorksheetEditableRanges(sheetName As String) As IReadOnlyList(Of (Name As String, References As String, RequiresAuthorization As Boolean))
            Using LockWorkbookOperation()
                Dim stored = GetWorksheetPart(sheetName).Worksheet.GetFirstChild(Of ProtectedRanges)()
                If stored Is Nothing Then Return Array.Empty(Of (Name As String, References As String, RequiresAuthorization As Boolean))()
                Dim ranges = stored.Elements(Of ProtectedRange)().Select(
                    Function(item) (Name:=item.Name?.Value, References:=item.SequenceOfReferences?.InnerText,
                                    RequiresAuthorization:=HasProtectedRangeAuthorization(item))).ToArray()
                Return Array.AsReadOnly(ranges)
            End Using
        End Function

        ''' <summary>Defines or removes a password-free editable range for worksheet protection.</summary>
        ''' <param name="sheetName">Name of an unprotected worksheet.</param>
        ''' <param name="name">Name of the editable range.</param>
        ''' <param name="ranges">One or more areas on the worksheet, or null to remove the definition.</param>
        ''' <remarks>Protect the worksheet after configuring the ranges. Existing definitions with password or identity restrictions require Excel.</remarks>
        Public Sub SetWorksheetEditableRange(sheetName As String, name As String, ranges As IReadOnlyList(Of ExcelRange))
            If String.IsNullOrWhiteSpace(name) Then Throw New ArgumentException("Expected a range name.", NameOf(name))
            Xml.XmlConvert.VerifyXmlChars(name)
            Dim addresses As String = Nothing
            If ranges IsNot Nothing Then
                If ranges.Count = 0 Then Throw New ArgumentException("Expected at least one editable area.", NameOf(ranges))
                addresses = String.Join(" ", ranges.Select(
                    Function(range)
                        ValidateFormattingRange(range)
                        If Not String.Equals(range.SheetName, sheetName, StringComparison.OrdinalIgnoreCase) Then
                            Throw New ArgumentException("The editable areas must belong to the selected worksheet.", NameOf(ranges))
                        End If
                        Return WorksheetRuleAddress(range)
                    End Function))
            End If
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim sheet = part.Worksheet
                If If(sheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Changing editable ranges on a protected worksheet")
                If sheet.Descendants(Of DocumentFormat.OpenXml.Office2010.Excel.ProtectedRange)().Any() Then
                    Throw UnsupportedOperation("Changing editable ranges in a worksheet with extended range protection")
                End If
                Dim stored = sheet.GetFirstChild(Of ProtectedRanges)()
                Dim existing = stored?.Elements(Of ProtectedRange)().SingleOrDefault(
                    Function(item) String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase))
                If existing IsNot Nothing AndAlso HasProtectedRangeAuthorization(existing) Then
                    Throw UnsupportedOperation("Changing a password- or identity-protected editable range")
                End If
                If addresses Is Nothing Then
                    If existing Is Nothing Then Return
                    existing.Remove()
                    If Not stored.HasChildren Then stored.Remove()
                Else
                    If stored Is Nothing Then
                        stored = New ProtectedRanges()
                        sheet.AddChild(stored)
                    End If
                    If existing Is Nothing Then existing = stored.AppendChild(New ProtectedRange With {.Name = name})
                    existing.SequenceOfReferences = New ListValue(Of StringValue) With {.InnerText = addresses}
                End If
                _changedSheets.Add(part)
            End Using
        End Sub

        Private Shared Function HasProtectedRangeAuthorization(range As ProtectedRange) As Boolean
            Return range.GetAttributes().Any(Function(attribute) attribute.LocalName <> "name" AndAlso attribute.LocalName <> "sqref")
        End Function

    End Class

End Namespace
