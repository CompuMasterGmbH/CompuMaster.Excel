Namespace ExcelOps

    ''' <summary>Identifies a worksheet drawing object by its stored identifier.</summary>
    Public NotInheritable Class ExcelWorksheetObjectInfo
        Friend Sub New(id As UInteger, name As String, description As String)
            Me.Id = id
            Me.Name = name
            Me.Description = description
        End Sub

        ''' <summary>Gets the drawing identifier within the worksheet.</summary>
        Public ReadOnly Property Id As UInteger

        ''' <summary>Gets the stored drawing name.</summary>
        Public ReadOnly Property Name As String

        ''' <summary>Gets the alternative text, if present.</summary>
        Public ReadOnly Property Description As String
    End Class

    ''' <summary>Describes a hyperlink attached to a worksheet cell.</summary>
    Public NotInheritable Class ExcelCellHyperlink
        ''' <summary>Gets or sets the external URI, if present.</summary>
        Public Property Target As Uri

        ''' <summary>Gets or sets a location within the target workbook, without its leading hash.</summary>
        Public Property Location As String

        ''' <summary>Gets or sets the optional text recorded with the hyperlink.</summary>
        Public Property DisplayText As String

        ''' <summary>Gets or sets the optional ScreenTip.</summary>
        Public Property ScreenTip As String
    End Class

    ''' <summary>Describes a legacy worksheet note.</summary>
    Public NotInheritable Class ExcelCellNote
        ''' <summary>Creates a note snapshot from its text and author.</summary>
        ''' <param name="text">The note's plain text.</param>
        ''' <param name="author">The name recorded as the note author.</param>
        Public Sub New(text As String, author As String)
            Me.Text = text
            Me.Author = author
        End Sub

        ''' <summary>Gets the note text.</summary>
        Public ReadOnly Property Text As String

        ''' <summary>Gets the saved author.</summary>
        Public ReadOnly Property Author As String
    End Class

End Namespace
