Imports System.Text
Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        Private Shared ReadOnly ExternalContentSheetSpan As New Regex(
            "\G(?:'(?<book>\[[1-9][0-9]*\])(?<first>(?:[^':\[\]]|'')+):(?<last>(?:[^':\[\]]|'')+)'|(?<book>\[[1-9][0-9]*\])(?<first>[\p{L}\p{M}\p{Nd}_.]+):(?<last>[\p{L}\p{M}\p{Nd}_.]+))!",
            RegexOptions.CultureInvariant)

        Private Function PrepareExcelCompatibleContentCopy(sheetName As String, destination As OpenXmlExcelDataOperations,
                                                            targetSheetName As String, existing As Sheet, links As SheetTransferLinks
                                                            ) As (Rewrite As Func(Of String, String), ImportNames As Func(Of List(Of DefinedName)))
            Dim workbook = WorkbookPart.Workbook
            Dim targetWorkbook = destination.WorkbookPart.Workbook
            Dim sheetOrder = SheetNames()
            Dim sourceSheets As New HashSet(Of String)(WorkSheetNames(), StringComparer.OrdinalIgnoreCase)
            Dim sameSession = WorkbookSession IsNot Nothing AndAlso WorkbookSession Is destination.WorkbookSession
            Dim sourcePath As New Lazy(Of Uri)(Function() TransferWorkbookPath(sameSession))
            Dim sourceScope = GetDefinedNameScope(workbook, sheetName)
            Dim existingScope = If(existing Is Nothing, Nothing, GetDefinedNameScope(targetWorkbook, targetSheetName))
            Dim targetScope = existingScope.GetValueOrDefault(CUInt(targetWorkbook.Sheets.ChildElements.Count))
            Dim sourceGlobal = ContentCopyNames(workbook, Nothing)
            Dim sourceLocal = ContentCopyNames(workbook, sourceScope)
            Dim targetGlobal = ContentCopyNames(targetWorkbook, Nothing)
            Dim targetLocal = ContentCopyNames(targetWorkbook, existingScope)
            Dim scheduled As New HashSet(Of DefinedName)
            Dim pending As New Queue(Of DefinedName)

            Dim observeName As Action(Of String, Boolean, Boolean) =
                Sub(name, invoked, localScope)
                    Dim destinationNames = If(localScope, targetLocal, targetGlobal)
                    Dim sourceNames = If(localScope, sourceLocal, sourceGlobal)
                    Dim definition As DefinedName = Nothing
                    If destinationNames.ContainsKey(name) OrElse Not sourceNames.TryGetValue(name, definition) Then Return
                    If invoked Then Throw UnsupportedOperation("Copying a formula that calls a source-defined name")
                    If scheduled.Add(definition) Then pending.Enqueue(definition)
                End Sub
            Dim resolveSheet As Func(Of String, String) =
                Function(referencedName)
                    If referencedName.StartsWith("[", StringComparison.Ordinal) Then
                        Dim external = ReadTransferExternalReference(referencedName)
                        If destination.MatchesTransferPath(external.Path) Then Return FormatSheetName(external.Sheet)
                        Return links.ReferenceTo(external.Path, external.SheetNames, external.Sheet, TransferExternalBook(WorkbookPart, external.Index))
                    End If
                    If Not sourceSheets.Contains(referencedName) Then Throw UnsupportedOperation("Copying a formula with an unknown worksheet qualifier")
                    Return links.ReferenceTo(sourcePath.Value, sheetOrder, referencedName)
                End Function
            Dim resolveSpan As Func(Of String, String, String, String) =
                Function(bookPrefix, first, last)
                    If bookPrefix.Length > 0 Then
                        Dim external = ReadTransferExternalReference(bookPrefix & first)
                        If destination.MatchesTransferPath(external.Path) Then Return FormatSheetSpan(first, last)
                        VerifyContentSheetSpan(external.SheetNames, first, last)
                        Return links.ReferenceToSpan(external.Path, external.SheetNames, first, last, TransferExternalBook(WorkbookPart, external.Index))
                    End If
                    VerifyContentSheetSpan(sheetOrder, first, last)
                    Return links.ReferenceToSpan(sourcePath.Value, sheetOrder, first, last)
                End Function

            Return (
                Function(formula) RewriteExcelContentFormula(formula, resolveSheet, resolveSpan,
                    Sub(name, invoked) observeName(name, invoked, True)),
                Function()
                    Dim imported As New List(Of DefinedName)
                    While pending.Count > 0
                        Dim definition = pending.Dequeue()
                        Dim localScope = definition.LocalSheetId IsNot Nothing
                        Dim copy = DirectCast(definition.CloneNode(True), DefinedName)
                        If localScope Then copy.LocalSheetId = New UInt32Value(targetScope)
                        ' An imported name's definition follows its own worksheet to the cell-copy destination.
                        copy.Text = RewriteExcelContentFormula(definition.Text,
                            Function(name) If(String.Equals(name, sheetName, StringComparison.OrdinalIgnoreCase),
                                              FormatSheetName(targetSheetName), resolveSheet(name)),
                            resolveSpan, Sub(name, invoked) observeName(name, invoked, localScope))
                        imported.Add(copy)
                    End While
                    Return imported
                End Function)
        End Function

        Private Shared Function ContentCopyNames(workbook As Workbook, scope As UInteger?) As Dictionary(Of String, DefinedName)
            Dim result As New Dictionary(Of String, DefinedName)(StringComparer.OrdinalIgnoreCase)
            If workbook.DefinedNames Is Nothing Then Return result
            For Each definition In workbook.DefinedNames.Elements(Of DefinedName)().
                Where(Function(item) item.LocalSheetId Is Nothing OrElse (scope.HasValue AndAlso item.LocalSheetId.Value = scope.Value)).
                OrderBy(Function(item) item.LocalSheetId IsNot Nothing)
                Dim name = definition.Name?.Value
                If Not String.IsNullOrEmpty(name) AndAlso Not name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) AndAlso
                   Not name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) Then result(name) = definition
            Next
            Return result
        End Function

        Private Shared Sub VerifyContentSheetSpan(sheets As IEnumerable(Of String), first As String, last As String)
            If Not sheets.Contains(first, StringComparer.OrdinalIgnoreCase) OrElse
               Not sheets.Contains(last, StringComparer.OrdinalIgnoreCase) Then Throw UnsupportedReferenceSyntax()
        End Sub

        Private Function RewriteExcelContentFormula(value As String, resolveSheet As Func(Of String, String),
                                                     resolveSpan As Func(Of String, String, String, String),
                                                     observeName As Action(Of String, Boolean)) As String
            If String.IsNullOrEmpty(value) Then Return value
            Dim result As New StringBuilder(value.Length)
            Dim position = 0
            While position < value.Length
                Dim literal = FormulaString.Match(value, position)
                Dim errorToken = FormulaErrorToken.Match(value, position)
                If literal.Success OrElse errorToken.Success Then
                    Dim token = If(literal.Success, literal, errorToken)
                    result.Append(token.Value)
                    position += token.Length
                    Continue While
                End If

                If ExternalContentName.Match(value, position).Success Then Throw UnsupportedOperation("Copying an external workbook defined name")
                Dim span = ExternalContentSheetSpan.Match(value, position)
                If Not span.Success Then span = FormulaSheetSpan.Match(value, position)
                If span.Success Then
                    position += span.Length
                    RejectQualifiedContentName(value, position)
                    result.Append(resolveSpan(span.Groups("book").Value, span.Groups("first").Value.Replace("''", "'"),
                                              span.Groups("last").Value.Replace("''", "'")))
                    Continue While
                End If

                Dim qualifier = FormulaSheet.Match(value, position)
                If qualifier.Success Then
                    position += qualifier.Length
                    RejectQualifiedContentName(value, position)
                    Dim external As Boolean
                    result.Append(resolveSheet(SheetNameFromToken(WorkbookPart, qualifier, external)))
                    Continue While
                End If

                If value(position) = "["c Then Throw UnsupportedOperation("Copying a formula with a structured reference")
                Dim number = FormulaNumber.Match(value, position)
                If number.Success Then
                    result.Append(number.Value)
                    position += number.Length
                    Continue While
                End If
                Dim name = FormulaName.Match(value, position)
                If name.Success Then
                    position += name.Length
                    Dim nextToken = SkipWhitespace(value, position)
                    observeName(name.Value, nextToken < value.Length AndAlso value(nextToken) = "("c)
                    result.Append(name.Value)
                Else
                    result.Append(value(position))
                    position += 1
                End If
            End While
            Return result.ToString()
        End Function

        Private Shared Sub RejectQualifiedContentName(value As String, start As Integer)
            If Not FormulaName.Match(value, start).Success Then Return
            Dim endpointEnd As Integer
            Dim endpoint = ReadEndpoint(value, start, endpointEnd)
            If endpoint IsNot Nothing AndAlso endpoint.IsCell Then Return
            If endpoint IsNot Nothing Then
                Dim nextToken = SkipWhitespace(value, endpointEnd)
                If nextToken < value.Length AndAlso value(nextToken) = ":"c Then Return
            End If
            Throw New NotSupportedException("Copying a formula with a sheet-qualified defined name is not supported.")
        End Sub
    End Class

End Namespace
