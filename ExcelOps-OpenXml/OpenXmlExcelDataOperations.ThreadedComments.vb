Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports Threads = DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the people stored for threaded comment authors and mentions.</summary>
        ''' <returns>Detached workbook people.</returns>
        Public Function GetThreadedCommentPeople() As IReadOnlyList(Of ExcelThreadedCommentPerson)
            Using LockWorkbookOperation()
                Return Array.AsReadOnly(ThreadedPeople(WorkbookPart).Select(
                    Function(person) New ExcelThreadedCommentPerson(Guid.Parse(person.Id.Value), DecodeText(person.DisplayName.Value),
                                                                   If(person.UserId Is Nothing, Nothing, DecodeText(person.UserId.Value)),
                                                                   If(person.ProviderId Is Nothing, Nothing, DecodeText(person.ProviderId.Value)))).ToArray())
            End Using
        End Function

        ''' <summary>Adds or updates a workbook person used by threaded comments.</summary>
        ''' <param name="person">Identity and display metadata supplied by the caller.</param>
        ''' <remarks>Updates the stored record by its identifier. It does not look up a provider identity or deliver notifications.</remarks>
        Public Sub SetThreadedCommentPerson(person As ExcelThreadedCommentPerson)
            If person Is Nothing Then Throw New ArgumentNullException(NameOf(person))
            If person.Id = Guid.Empty OrElse String.IsNullOrWhiteSpace(person.DisplayName) OrElse
               (Not String.IsNullOrEmpty(person.ProviderId) AndAlso String.IsNullOrEmpty(person.UserId)) Then
                Throw New ArgumentException("Expected a workbook person identifier, display name and any required provider user identifier.", NameOf(person))
            End If
            Using LockWorkbookOperation()
                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            Dim parts = book.WorkbookPersonParts.SingleOrDefault()
                            If parts Is Nothing Then
                                parts = book.AddNewPart(Of WorkbookPersonPart)()
                                parts.PersonList = New Threads.PersonList()
                            End If
                            Dim id = ThreadedGuid(person.Id)
                            Dim stored = parts.PersonList.Elements(Of Threads.Person)().
                                SingleOrDefault(Function(item) String.Equals(item.Id?.Value, id, StringComparison.OrdinalIgnoreCase))
                            If stored Is Nothing Then stored = parts.PersonList.AppendChild(New Threads.Person With {.Id = id})
                            stored.DisplayName = EncodeText(person.DisplayName)
                            stored.ProviderId = If(person.ProviderId Is Nothing, Nothing, New StringValue(EncodeText(person.ProviderId)))
                            stored.UserId = If(person.UserId Is Nothing, Nothing, New StringValue(EncodeText(person.UserId)))
                            parts.PersonList.Save()
                        End Sub, resetFormulaResults:=False)
                    changes.Apply()
                End Using
            End Using
        End Sub

        ''' <summary>Reads the thread and replies stored at a worksheet cell.</summary>
        ''' <param name="cell">Cell whose thread is requested.</param>
        ''' <returns>Detached entries in package order. An empty list indicates that the cell has no thread.</returns>
        Public Function GetCellThreadedComments(cell As ExcelCell) As IReadOnlyList(Of ExcelThreadedCommentEntry)
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            Using LockWorkbookOperation()
                Dim entries = ThreadedCellEntries(GetWorksheetPart(cell.SheetName), cell)
                Dim resolved = entries.Any(Function(item) item.ParentId Is Nothing AndAlso If(item.Done?.Value, False))
                Return Array.AsReadOnly(entries.Select(Function(item) ReadThreadedEntry(item, resolved)).ToArray())
            End Using
        End Function

        ''' <summary>Starts a threaded comment or adds a reply to the cell's thread.</summary>
        ''' <param name="cell">Cell anchoring the conversation.</param>
        ''' <param name="authorId">Identifier of a person in the workbook.</param>
        ''' <param name="text">Plain comment text.</param>
        ''' <param name="parentId">Identifier of the top-level comment when adding a reply.</param>
        ''' <param name="mentions">Stored workbook people and their spans within the comment text.</param>
        ''' <returns>Identifier assigned to the new comment or reply.</returns>
        Public Function AddCellThreadedComment(cell As ExcelCell, authorId As Guid, text As String,
                                               Optional parentId As Guid? = Nothing,
                                               Optional mentions As IReadOnlyList(Of ExcelThreadedCommentMention) = Nothing) As Guid
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            If String.IsNullOrWhiteSpace(text) OrElse text.Length > 32767 Then Throw New ArgumentException("Expected comment text of at most 32767 characters.", NameOf(text))
            Dim spans = If(mentions?.ToArray(), Array.Empty(Of ExcelThreadedCommentMention)())
            If spans.Any(Function(span) span Is Nothing) Then Throw New ArgumentException("Expected mention spans.", NameOf(mentions))
            spans = spans.OrderBy(Function(span) span.StartIndex).ToArray()
            Dim boundary = 0
            For Each span In spans
                If span.Length <= 0 OrElse span.StartIndex < boundary OrElse span.StartIndex > text.Length - span.Length Then
                    Throw New ArgumentException("Expected nonoverlapping mention spans within the comment.", NameOf(mentions))
                End If
                boundary = span.StartIndex + span.Length
                If Char.IsLowSurrogate(text(span.StartIndex)) OrElse (boundary < text.Length AndAlso Char.IsLowSurrogate(text(boundary))) Then
                    Throw New ArgumentException("A mention must start and end on a character boundary.", NameOf(mentions))
                End If
            Next

            Dim id = Guid.NewGuid()
            Using LockWorkbookOperation()
                Dim people = ThreadedPeople(WorkbookPart).Select(Function(person) Guid.Parse(person.Id.Value)).ToHashSet()
                If Not people.Contains(authorId) Then Throw New ArgumentException("The comment author is missing from the workbook.", NameOf(authorId))
                If spans.Any(Function(span) Not people.Contains(span.PersonId)) Then Throw New ArgumentException("A mentioned person is missing from the workbook.", NameOf(mentions))
                EditWorksheetPackage(cell.SheetName,
                    Sub(part)
                        Dim entries = ThreadedCellEntries(part, cell)
                        Dim root = entries.SingleOrDefault(Function(item) item.ParentId Is Nothing)
                        If parentId.HasValue Then
                            If root Is Nothing OrElse Guid.Parse(root.Id.Value) <> parentId.Value Then
                                Throw New ArgumentException("The parent must be the top-level comment on this cell.", NameOf(parentId))
                            End If
                        ElseIf entries.Length > 0 OrElse FindCellNote(part.WorksheetCommentsPart?.Comments, cell.Address) IsNot Nothing Then
                            Throw UnsupportedOperation("Adding a threaded comment to a cell with an existing thread or note")
                        End If

                        Dim commentsPart = part.WorksheetThreadedCommentsParts.SingleOrDefault()
                        If commentsPart Is Nothing Then
                            commentsPart = part.AddNewPart(Of WorksheetThreadedCommentsPart)()
                            commentsPart.ThreadedComments = New Threads.ThreadedComments()
                        End If
                        Dim comment As New Threads.ThreadedComment With {
                            .Id = ThreadedGuid(id), .Ref = cell.Address, .DT = DateTime.UtcNow, .PersonId = ThreadedGuid(authorId),
                            .ThreadedCommentText = New Threads.ThreadedCommentText(EncodeText(text))
                        }
                        If parentId.HasValue Then comment.ParentId = ThreadedGuid(parentId.Value)
                        If spans.Length > 0 Then
                            comment.ThreadedCommentMentions = New Threads.ThreadedCommentMentions(spans.Select(
                                Function(span) New Threads.Mention With {.MentionId = ThreadedGuid(Guid.NewGuid()), .MentionpersonId = ThreadedGuid(span.PersonId),
                                                                        .StartIndex = CUInt(span.StartIndex), .Length = CUInt(span.Length)}))
                        End If
                        commentsPart.ThreadedComments.AppendChild(comment)
                        commentsPart.ThreadedComments.Save()
                        UpdateThreadedPlaceholder(part, cell, If(root, comment), entries.Append(comment))
                    End Sub)
            End Using
            Return id
        End Function

        ''' <summary>Marks a cell's comment thread resolved or reopens it.</summary>
        ''' <param name="cell">Cell anchoring the conversation.</param>
        ''' <param name="resolved">Whether the conversation should be resolved.</param>
        Public Sub SetCellThreadedCommentResolved(cell As ExcelCell, resolved As Boolean)
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            EditWorksheetPackage(cell.SheetName,
                Sub(part)
                    Dim entries = ThreadedCellEntries(part, cell)
                    Dim root = entries.SingleOrDefault(Function(item) item.ParentId Is Nothing)
                    If root Is Nothing Then Throw New ArgumentException("The cell has no threaded comment.", NameOf(cell))
                    root.Done = resolved
                    part.WorksheetThreadedCommentsParts.Single().ThreadedComments.Save()
                End Sub)
        End Sub

        ''' <summary>Removes the threaded comment and all its replies from a cell.</summary>
        ''' <param name="cell">Cell anchoring the conversation.</param>
        ''' <returns>True when a thread was removed.</returns>
        Public Function RemoveCellThreadedComment(cell As ExcelCell) As Boolean
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            Using LockWorkbookOperation()
                If ThreadedCellEntries(GetWorksheetPart(cell.SheetName), cell).Length = 0 Then Return False
                EditWorksheetPackage(cell.SheetName,
                    Sub(part)
                        Dim commentsPart = part.WorksheetThreadedCommentsParts.Single()
                        For Each entry In ThreadedCellEntries(part, cell)
                            entry.Remove()
                        Next
                        If commentsPart.ThreadedComments.HasChildren Then
                            commentsPart.ThreadedComments.Save()
                        Else
                            part.DeletePart(commentsPart)
                        End If
                        Dim comments = part.WorksheetCommentsPart?.Comments
                        Dim placeholder = FindCellNote(comments, cell.Address)
                        If IsThreadedPlaceholder(comments, placeholder) Then UpdateCellNote(part, cell, Nothing)
                    End Sub)
                Return True
            End Using
        End Function

        Private Shared Function ThreadedPeople(book As WorkbookPart) As IEnumerable(Of Threads.Person)
            Return If(book.WorkbookPersonParts.SingleOrDefault()?.PersonList?.Elements(Of Threads.Person)(), Enumerable.Empty(Of Threads.Person)())
        End Function

        Private Shared Function ThreadedCellEntries(part As WorksheetPart, cell As ExcelCell) As Threads.ThreadedComment()
            Dim comments = part.WorksheetThreadedCommentsParts.SingleOrDefault()?.ThreadedComments
            If comments Is Nothing Then Return Array.Empty(Of Threads.ThreadedComment)()
            Dim stored = comments.Elements(Of Threads.ThreadedComment)().ToArray()
            Dim roots = stored.Where(Function(item) item.ParentId Is Nothing AndAlso
                String.Equals(item.Ref?.Value, cell.Address, StringComparison.OrdinalIgnoreCase)).ToArray()
            Dim rootIds = roots.Select(Function(item) item.Id.Value).ToHashSet(StringComparer.OrdinalIgnoreCase)
            Return stored.Where(Function(item) rootIds.Contains(If(item.ParentId?.Value, item.Id.Value))).ToArray()
        End Function

        Private Shared Function ReadThreadedEntry(item As Threads.ThreadedComment, resolved As Boolean) As ExcelThreadedCommentEntry
            Dim parent As Guid? = If(item.ParentId Is Nothing, Nothing, CType(Guid.Parse(item.ParentId.Value), Guid?))
            Dim time As DateTime? = item.DT?.Value
            If time.HasValue Then time = If(time.Value.Kind = DateTimeKind.Unspecified, DateTime.SpecifyKind(time.Value, DateTimeKind.Utc), time.Value.ToUniversalTime())
            Dim mentions = If(item.ThreadedCommentMentions?.Elements(Of Threads.Mention)(), Enumerable.Empty(Of Threads.Mention)()).
                Select(Function(span) New ExcelThreadedCommentMention(Guid.Parse(span.MentionpersonId.Value), CInt(span.StartIndex.Value), CInt(span.Length.Value)))
            Return New ExcelThreadedCommentEntry(Guid.Parse(item.Id.Value), Guid.Parse(item.PersonId.Value), parent,
                                                 DecodeText(If(item.ThreadedCommentText?.Text, "")), time, resolved, mentions)
        End Function

        Private Sub UpdateThreadedPlaceholder(part As WorksheetPart, cell As ExcelCell, root As Threads.ThreadedComment,
                                              entries As IEnumerable(Of Threads.ThreadedComment))
            Dim summary = "[Threaded comment]" & vbLf & vbLf &
                String.Join(vbLf, entries.Select(Function(item) If(item.ParentId Is Nothing, "Comment: ", "Reply: ") &
                                                                DecodeText(If(item.ThreadedCommentText?.Text, ""))))
            If summary.Length > 32767 Then
                summary = summary.Substring(0, If(Char.IsHighSurrogate(summary(32766)), 32766, 32767))
            End If
            UpdateCellNote(part, cell, New ExcelCellNote(summary, "tc=" & root.Id.Value))
            Dim comments = part.WorksheetCommentsPart.Comments
            Dim note = FindCellNote(comments, cell.Address)
            If Not note.NamespaceDeclarations.Any(Function(item) item.Key = "xr") Then note.AddNamespaceDeclaration("xr", WorksheetRevisionNamespace)
            If note.MCAttributes Is Nothing Then note.MCAttributes = New MarkupCompatibilityAttributes()
            Dim ignorable = If(note.MCAttributes.Ignorable?.Value, "").Split({" "c}, StringSplitOptions.RemoveEmptyEntries)
            If Not ignorable.Contains("xr", StringComparer.Ordinal) Then note.MCAttributes.Ignorable = String.Join(" ", ignorable.Append("xr"))
            note.SetAttribute(New OpenXmlAttribute("xr", "uid", WorksheetRevisionNamespace, root.Id.Value))
            comments.Save()
        End Sub

        Private Shared Function IsThreadedPlaceholder(comments As Comments, note As Comment) As Boolean
            Dim id As Guid
            If note?.AuthorId Is Nothing OrElse note.AuthorId.Value > Integer.MaxValue Then Return False
            Dim author = comments?.Authors?.Elements(Of Author)().ElementAtOrDefault(CInt(note.AuthorId.Value))?.Text
            Return author IsNot Nothing AndAlso author.StartsWith("tc=", StringComparison.OrdinalIgnoreCase) AndAlso Guid.TryParse(author.Substring(3), id)
        End Function

        Private Shared Function ThreadedGuid(id As Guid) As String
            Return id.ToString("B").ToUpperInvariant()
        End Function

    End Class

End Namespace
