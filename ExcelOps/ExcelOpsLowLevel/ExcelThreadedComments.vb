Namespace ExcelOps

    ''' <summary>Describes a person stored in the workbook's threaded comment metadata.</summary>
    Public NotInheritable Class ExcelThreadedCommentPerson

        ''' <summary>Creates a workbook person with a local or provider-supplied identity.</summary>
        ''' <param name="id">Unique person identifier within the workbook.</param>
        ''' <param name="displayName">Name displayed beside a comment.</param>
        ''' <param name="userId">Provider-issued user identifier. When omitted, a local identity uses the display name.</param>
        ''' <param name="providerId">Excel identity provider token. None denotes a local identity.</param>
        Public Sub New(id As Guid, displayName As String, Optional userId As String = Nothing, Optional providerId As String = "None")
            Me.Id = id
            Me.DisplayName = displayName
            Me.UserId = If(userId, If(providerId = "None", displayName, Nothing))
            Me.ProviderId = providerId
        End Sub

        ''' <summary>Gets the person identifier used in comments and mentions.</summary>
        Public ReadOnly Property Id As Guid
        ''' <summary>Gets the person's display name.</summary>
        Public ReadOnly Property DisplayName As String
        ''' <summary>Gets the provider-issued user identifier, when present.</summary>
        Public ReadOnly Property UserId As String
        ''' <summary>Gets the provider token, when present.</summary>
        Public ReadOnly Property ProviderId As String

    End Class

    ''' <summary>Associates a span of comment text with a stored workbook person.</summary>
    Public NotInheritable Class ExcelThreadedCommentMention

        ''' <summary>Creates a mention within a comment.</summary>
        ''' <param name="personId">Identifier of the mentioned workbook person.</param>
        ''' <param name="startIndex">Zero-based UTF-16 position in the comment text.</param>
        ''' <param name="length">Length of the mention in UTF-16 code units.</param>
        Public Sub New(personId As Guid, startIndex As Integer, length As Integer)
            Me.PersonId = personId
            Me.StartIndex = startIndex
            Me.Length = length
        End Sub

        ''' <summary>Gets the identifier of the mentioned workbook person.</summary>
        Public ReadOnly Property PersonId As Guid
        ''' <summary>Gets the zero-based start of the mention text.</summary>
        Public ReadOnly Property StartIndex As Integer
        ''' <summary>Gets the length of the mention text.</summary>
        Public ReadOnly Property Length As Integer

    End Class

    ''' <summary>Describes a stored threaded comment or a reply.</summary>
    Public NotInheritable Class ExcelThreadedCommentEntry

        Friend Sub New(id As Guid, authorId As Guid, parentId As Guid?, text As String, createdUtc As DateTime?,
                       resolved As Boolean, mentions As IEnumerable(Of ExcelThreadedCommentMention))
            Me.Id = id
            Me.AuthorId = authorId
            Me.ParentId = parentId
            Me.Text = text
            Me.CreatedUtc = createdUtc
            Me.Resolved = resolved
            Me.Mentions = Array.AsReadOnly(mentions.ToArray())
        End Sub

        ''' <summary>Gets the comment identifier.</summary>
        Public ReadOnly Property Id As Guid
        ''' <summary>Gets the identifier of the stored author.</summary>
        Public ReadOnly Property AuthorId As Guid
        ''' <summary>Gets the parent comment identifier for a reply.</summary>
        Public ReadOnly Property ParentId As Guid?
        ''' <summary>Gets the comment text.</summary>
        Public ReadOnly Property Text As String
        ''' <summary>Gets the original creation time in UTC, when stored.</summary>
        Public ReadOnly Property CreatedUtc As DateTime?
        ''' <summary>Gets the thread's resolved state.</summary>
        Public ReadOnly Property Resolved As Boolean
        ''' <summary>Gets the saved mentions in this entry.</summary>
        Public ReadOnly Property Mentions As IReadOnlyList(Of ExcelThreadedCommentMention)

    End Class

End Namespace
