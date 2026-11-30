Imports System.Globalization
Imports System.IO
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function ExternalWorkbookPartAt(index As Integer) As ExternalWorkbookPart
            Dim reference = WorkbookPart.Workbook.ExternalReferences?.Elements(Of ExternalReference)().ElementAtOrDefault(index - 1)
            Dim part As OpenXmlPart = Nothing
            If reference?.Id Is Nothing OrElse Not WorkbookPart.TryGetPartById(reference.Id.Value, part) Then Return Nothing
            Return TryCast(part, ExternalWorkbookPart)
        End Function

        Private Function ExternalWorkbookData(index As Integer) As ExternalBook
            Return ExternalWorkbookPartAt(index)?.ExternalLink?.GetFirstChild(Of ExternalBook)()
        End Function

        Private Function ExternalWorkbookUri(index As Integer) As Uri
            Dim link = ExternalWorkbookPartAt(index)
            Dim relationshipId As String = link?.ExternalLink?.GetFirstChild(Of ExternalBook)()?.Id?.Value
            If relationshipId Is Nothing Then Return Nothing
            Return link.ExternalRelationships.FirstOrDefault(Function(item) item.Id = relationshipId)?.Uri
        End Function

        Private NotInheritable Partial Class FormulaCalculation
            Private ReadOnly _externalWorkbooks As New Dictionary(Of Integer, FormulaCalculation)

            Private Function ResolveReference(area As FormulaArea, Optional allowOffline As Boolean = False) As FormulaCalculation
                If area.SourceWorkbook IsNot Nothing Then Return ForWorkbook(area.SourceWorkbook)
                If Not area.WorkbookIndex.HasValue Then Return Me
                Return ResolveExternalWorkbook(area.WorkbookIndex.Value, allowOffline)
            End Function

            Private Function ResolveExternalWorkbook(index As Integer, allowOffline As Boolean) As FormulaCalculation
                Dim source As FormulaCalculation = Nothing
                If _externalWorkbooks.TryGetValue(index, source) Then Return source

                Dim uri = _owner.ExternalWorkbookUri(index)
                Dim workbook = If(_run.ExternalScope?.Mode = OpenXmlExternalReferenceMode.UseCachedLinkValues,
                                  Nothing, FindExternalWorkbook(uri, allowOpen:=True))
                If workbook Is Nothing Then
                    If allowOffline AndAlso _run.OfflineCache IsNot Nothing AndAlso
                        If(_run.ExternalScope?.Mode, OpenXmlExternalReferenceMode.PreferOpenWorkbooks) <> OpenXmlExternalReferenceMode.OpenLinkedWorkbooks Then Return Nothing
                    Throw New UnavailableExternalWorkbookException(index)
                End If
                source = ForWorkbook(workbook)
                _externalWorkbooks.Add(index, source)
                Return source
            End Function

            Private Function FindOpenWorkbookByName(name As String) As OpenXmlExcelDataOperations
                If String.Equals(Path.GetFileName(ReferencePath(_owner)), name, StringComparison.OrdinalIgnoreCase) Then Return _owner
                If _run.Session Is Nothing Then Return Nothing
                Dim entry As ExcelDataOperationsBase = Nothing
                If _run.Session.Workbooks.TryGetValue(name, entry) AndAlso Not entry.IsClosed Then
                    Return TryCast(entry, OpenXmlExcelDataOperations)
                End If
                Dim matches = _run.Session.Workbooks.Values.OfType(Of OpenXmlExcelDataOperations)().Where(
                    Function(workbook) Not workbook.IsClosed AndAlso
                        String.Equals(Path.GetFileName(ReferencePath(workbook)), name, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray()
                Return If(matches.Length = 1, matches(0), Nothing)
            End Function

            Private Function FindWorkbookForTextReference(qualifier As String, ByRef sheet As String) As OpenXmlExcelDataOperations
                If _run.ExternalScope?.Mode = OpenXmlExternalReferenceMode.UseCachedLinkValues Then Return Nothing
                Dim closing = qualifier.LastIndexOf("]"c)
                If closing < 0 Then Return Nothing
                Dim opening = qualifier.LastIndexOf("["c, closing)
                If opening < 0 OrElse closing <= opening + 1 OrElse closing + 1 >= qualifier.Length Then Return Nothing
                sheet = qualifier.Substring(closing + 1)
                Dim name = qualifier.Substring(opening + 1, closing - opening - 1)
                If opening = 0 Then Return FindOpenWorkbookByName(name)
                Dim uri As Uri = Nothing
                If Not Uri.TryCreate(qualifier.Substring(0, opening) & name, UriKind.RelativeOrAbsolute, uri) Then Return Nothing
                Return FindExternalWorkbook(uri)
            End Function

            Private Function FindExternalWorkbook(uri As Uri, Optional allowOpen As Boolean = False) As OpenXmlExcelDataOperations
                If uri Is Nothing OrElse (_run.Session Is Nothing AndAlso _run.ExternalScope Is Nothing) Then Return Nothing
                Dim session = _owner.WorkbookSession
                If Not uri.IsAbsoluteUri AndAlso session IsNot Nothing Then
                    Dim temporaryLinks As IReadOnlyDictionary(Of String, Uri) = Nothing
                    If Not _run.TemporaryLinks.TryGetValue(session, temporaryLinks) Then
                        temporaryLinks = session.SnapshotTemporaryLinks()
                        _run.TemporaryLinks.Add(session, temporaryLinks)
                    End If
                    Dim resolved As Uri = Nothing
                    If temporaryLinks.TryGetValue(uri.OriginalString, resolved) Then uri = resolved
                End If
                If uri.IsAbsoluteUri AndAlso Not uri.IsFile Then Return Nothing
                Dim relativePath As String = Nothing
                Dim linkedPath As String = Nothing
                If uri.IsAbsoluteUri Then
                    linkedPath = uri.LocalPath
                Else
                    relativePath = Uri.UnescapeDataString(uri.OriginalString).Replace("/"c, Path.DirectorySeparatorChar).Replace("\"c, Path.DirectorySeparatorChar)
                    If Path.IsPathRooted(relativePath) OrElse relativePath.IndexOf(":"c) >= 0 Then Return Nothing
                    Dim ownerPath = ReferencePath(_owner)
                    If Not String.IsNullOrEmpty(ownerPath) Then
                        linkedPath = Path.GetFullPath(Path.Combine(Path.GetDirectoryName(ownerPath), relativePath))
                    End If
                End If

                If linkedPath IsNot Nothing Then
                    Dim scoped = _run.ExternalScope?.FindOpened(linkedPath)
                    If scoped IsNot Nothing Then Return scoped
                    Dim pathMatch = _run.Session?.Workbooks.Values.OfType(Of OpenXmlExcelDataOperations)().FirstOrDefault(
                        Function(workbook) Not workbook.IsClosed AndAlso
                            String.Equals(ReferencePath(workbook), linkedPath, ExternalCalculationScope.PathComparison))
                    If pathMatch IsNot Nothing Then Return pathMatch
                End If

                Dim temporaryWorkbook = FindTemporaryWorkbook(relativePath)
                If temporaryWorkbook IsNot Nothing Then Return temporaryWorkbook

                If allowOpen AndAlso linkedPath IsNot Nothing AndAlso
                    _run.ExternalScope?.Mode = OpenXmlExternalReferenceMode.OpenLinkedWorkbooks Then
                    Dim opened = _run.ExternalScope.OpenSource(linkedPath, _owner)
                    _run.Session = _run.ExternalScope.Root._formulaSession?.Snapshot()
                    Return opened
                End If
                Return Nothing
            End Function

            Private Function FindTemporaryWorkbook(relativePath As String) As OpenXmlExcelDataOperations
                If _run.Session Is Nothing OrElse relativePath Is Nothing OrElse Path.GetFileName(relativePath) <> relativePath Then Return Nothing
                Dim temporaryMatch = _run.Session.Workbooks.Values.OfType(Of OpenXmlExcelDataOperations)().FirstOrDefault(
                    Function(workbook) Not workbook.IsClosed AndAlso String.Equals(workbook.TemporaryWorkbookName, relativePath, StringComparison.Ordinal))
                If temporaryMatch IsNot Nothing Then Return temporaryMatch
                Dim workbookEntry As ExcelDataOperationsBase = Nothing
                If Not _run.Session.Workbooks.TryGetValue(relativePath, workbookEntry) OrElse
                   workbookEntry.IsClosed Then Return Nothing
                Dim source = TryCast(workbookEntry, OpenXmlExcelDataOperations)
                If source Is Nothing OrElse Not String.IsNullOrEmpty(ReferencePath(source)) Then Return Nothing
                Return source
            End Function

            Private Function ReferencePath(workbook As OpenXmlExcelDataOperations) As String
                Return If(workbook Is _run.CopyWorkbook, _run.CopySourcePath, workbook.FilePath)
            End Function
        End Class

    End Class

End Namespace
