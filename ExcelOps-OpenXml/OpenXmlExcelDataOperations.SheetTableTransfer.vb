Imports System.Globalization
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function PrepareExcelTableTransfers(assigned As Dictionary(Of String, String),
                                                    destination As OpenXmlExcelDataOperations) As ExcelTableTransferPlan
            Dim result As New ExcelTableTransferPlan()
            Dim targetTables = destination.WorkbookPart.WorksheetParts.SelectMany(Function(sheet) sheet.TableDefinitionParts).
                Select(AddressOf destination.CurrentTable).ToArray()
            Dim usedNames = New HashSet(Of String)(targetTables.SelectMany(Function(table) ExcelTableNames(table)), StringComparer.OrdinalIgnoreCase)
            For Each book In {destination.WorkbookPart.Workbook, WorkbookPart.Workbook}
                If book.DefinedNames IsNot Nothing Then
                    usedNames.UnionWith(book.DefinedNames.Elements(Of DefinedName)().Select(Function(item) item.Name.Value))
                End If
            Next
            Dim nextId = targetTables.Select(Function(table) table.Id.Value).DefaultIfEmpty().Max()
            For Each reference In WorkbookSheets()
                Dim worksheet = TryCast(WorkbookPart.GetPartById(reference.Id.Value), WorksheetPart)
                If worksheet Is Nothing Then Continue For
                For Each part In worksheet.TableDefinitionParts
                    Dim original = CurrentTable(part)
                    Dim aliases = ExcelTableNames(original).ToArray()
                    result.KnownNames.UnionWith(aliases)
                    If Not assigned.ContainsKey(reference.Name.Value) Then Continue For
                    ValidateTransferTable(part, original)
                    Dim originalName = original.DisplayName.Value
                    Dim newName = originalName
                    Dim suffix = 2
                    While Not usedNames.Add(newName)
                        Dim tag = "_" & suffix.ToString(CultureInfo.InvariantCulture)
                        newName = originalName.Substring(0, System.Math.Min(originalName.Length, 255 - tag.Length)) & tag
                        suffix += 1
                    End While
                    nextId += 1UI
                    Dim copy = DirectCast(original.CloneNode(True), Table)
                    copy.Id = nextId
                    copy.Name = newName
                    copy.DisplayName = newName
                    result.Targets.Add(part, copy)
                    For Each aliasName In aliases
                        result.Names.Add(aliasName, newName)
                    Next
                Next
            Next
            Return result
        End Function

        Private Shared Function ExcelTableNames(table As Table) As IEnumerable(Of String)
            Return {table.Name?.Value, table.DisplayName?.Value}.Where(Function(name) Not String.IsNullOrEmpty(name)).Distinct(StringComparer.OrdinalIgnoreCase)
        End Function

        Private Sub ValidateTransferTable(part As TableDefinitionPart, table As Table)
            If PartHasTableRelationships(part) OrElse table.DisplayName Is Nothing OrElse table.Reference Is Nothing OrElse
                table.ChildElements.Any(Function(child) Not (TypeOf child Is AutoFilter OrElse TypeOf child Is SortState OrElse
                    TypeOf child Is TableColumns OrElse TypeOf child Is TableStyleInfo)) Then
                Throw UnsupportedOperation("Transferring an extended or externally linked Excel table")
            End If
            If table.Descendants().Prepend(table).Any(
                Function(item) item.GetAttributes().Any(Function(attribute) attribute.LocalName.EndsWith("DxfId", StringComparison.OrdinalIgnoreCase) OrElse
                    attribute.LocalName.EndsWith("CellStyle", StringComparison.OrdinalIgnoreCase))) Then
                Throw UnsupportedOperation("Transferring an Excel table with custom table cell-style references")
            End If
            Dim style = table.GetFirstChild(Of TableStyleInfo)()?.Name?.Value
            If style IsNot Nothing AndAlso CurrentStyles?.TableStyles?.Elements(Of TableStyle)().
                Any(Function(item) String.Equals(item.Name?.Value, style, StringComparison.OrdinalIgnoreCase)) = True Then
                Throw UnsupportedOperation("Transferring an Excel table with a custom table style")
            End If
        End Sub

        Private Shared Function PartHasTableRelationships(part As TableDefinitionPart) As Boolean
            Return part.Parts.Any() OrElse part.ExternalRelationships.Any() OrElse part.HyperlinkRelationships.Any()
        End Function

        Private NotInheritable Class ExcelTableTransferPlan
            Friend ReadOnly KnownNames As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            Friend ReadOnly Names As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            Friend ReadOnly Targets As New Dictionary(Of TableDefinitionPart, Table)

            Friend Function TransferredName(name As String, qualifier As String) As String
                If qualifier IsNot Nothing OrElse Not KnownNames.Contains(name) Then Return name
                Dim target As String = Nothing
                If Names.TryGetValue(name, target) Then Return target
                Throw New NotSupportedException("A referenced Excel table must be transferred with its dependent worksheet.")
            End Function
        End Class

    End Class

End Namespace
