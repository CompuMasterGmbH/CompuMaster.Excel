Imports System.Globalization
Imports System.IO
Imports System.Net
Imports System.Text

Namespace ExcelOps

    ''' <summary>Writes a worksheet export within the shared HTML resource budget.</summary>
    Public NotInheritable Class HtmlExportWriter
        Inherits TextWriter

        Private ReadOnly _limits As HtmlExportResourceLimits
        Private ReadOnly _budget As Budget

        Private NotInheritable Class Budget
            Friend Characters As Long
            Friend Cells As Long
            Friend InlineCharacters As Long
            Friend Media As HtmlExportMedia
        End Class

        Friend Sub New(builder As StringBuilder, limits As HtmlExportResourceLimits)
            Me.New(builder, limits, New Budget())
        End Sub

        Private Sub New(builder As StringBuilder, limits As HtmlExportResourceLimits, reservation As Budget)
            Me.Builder = builder
            _limits = limits
            _budget = reservation
        End Sub

        Friend ReadOnly Property Builder As StringBuilder

        Friend Property Media As HtmlExportMedia
            Get
                Return _budget.Media
            End Get
            Set(value As HtmlExportMedia)
                _budget.Media = value
            End Set
        End Property

        Friend Function CreateCapture() As HtmlExportWriter
            Return New HtmlExportWriter(New StringBuilder(), _limits, _budget)
        End Function

        Friend ReadOnly Property HasLimits As Boolean
            Get
                Return _limits IsNot Nothing
            End Get
        End Property

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property Encoding As Encoding
            Get
                Return System.Text.Encoding.Unicode
            End Get
        End Property

        ''' <summary>Reserves the grid positions of one worksheet before rendering.</summary>
        ''' <param name="rows">The number of rows in the final export rectangle.</param>
        ''' <param name="columns">The number of columns in the final export rectangle.</param>
        ''' <exception cref="ArgumentOutOfRangeException">A dimension is negative.</exception>
        ''' <exception cref="HtmlExportLimitExceededException">A worksheet or workbook grid limit is exceeded.</exception>
        Public Sub ReserveWorksheet(rows As Integer, columns As Integer)
            If rows < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rows))
            If columns < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columns))
            If _limits Is Nothing Then Return
            Dim cells = CLng(rows) * columns
            If cells > _limits.MaxWorksheetCells Then
                Throw New HtmlExportLimitExceededException(NameOf(HtmlExportResourceLimits.MaxWorksheetCells), _limits.MaxWorksheetCells, cells)
            End If
            If cells > _limits.MaxWorkbookCells - _budget.Cells Then
                Throw New HtmlExportLimitExceededException(NameOf(HtmlExportResourceLimits.MaxWorkbookCells), _limits.MaxWorkbookCells, _budget.Cells + cells)
            End If
            _budget.Cells += cells
        End Sub

        ''' <summary>Appends markup to the export.</summary>
        ''' <param name="value">The markup to append.</param>
        ''' <returns>This writer.</returns>
        Public Function Append(value As String) As HtmlExportWriter
            Write(value)
            Return Me
        End Function

        ''' <inheritdoc cref="Append(String)"/>
        Public Function Append(value As Char) As HtmlExportWriter
            Write(value)
            Return Me
        End Function

        ''' <summary>Appends a number to the export.</summary>
        ''' <param name="value">The number to append.</param>
        ''' <returns>This writer.</returns>
        Public Function Append(value As Integer) As HtmlExportWriter
            Write(value.ToString(CultureInfo.InvariantCulture))
            Return Me
        End Function

        ''' <summary>Appends text encoded for HTML.</summary>
        ''' <param name="value">The text to encode and append.</param>
        ''' <returns>This writer.</returns>
        Public Function AppendEncoded(value As String) As HtmlExportWriter
            WebUtility.HtmlEncode(value, Me)
            Return Me
        End Function

        ''' <summary>Appends markup followed by the platform line ending.</summary>
        ''' <param name="value">The markup to append before the line ending.</param>
        ''' <returns>This writer.</returns>
        Public Function AppendLine(Optional value As String = Nothing) As HtmlExportWriter
            ReserveCharacters(CLng(If(value?.Length, 0)) + Environment.NewLine.Length)
            Builder.AppendLine(value)
            Return Me
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub Write(value As String)
            ReserveCharacters(If(value?.Length, 0))
            Builder.Append(value)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub Write(value As Char)
            ReserveCharacters(1)
            Builder.Append(value)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub Write(buffer As Char(), index As Integer, count As Integer)
            ReserveCharacters(count)
            Builder.Append(buffer, index, count)
        End Sub

        Friend Sub AppendMarkup(generator As Action(Of StringBuilder))
            Dim start = Builder.Length
            Dim inlineStart = _budget.InlineCharacters
            generator(Builder)
            ReserveCharacters(Builder.Length - start - (_budget.InlineCharacters - inlineStart))
        End Sub

        Friend Sub ReserveInline(characters As Long)
            Dim limits = If(_limits, HtmlExportResourceLimits.Default)
            Dim required = _budget.InlineCharacters + characters
            HtmlExportMedia.CheckLimit(NameOf(limits.MaxInlineCharacters), limits.MaxInlineCharacters, required)
            CheckTotal(_budget.Characters + required, limits)
            _budget.InlineCharacters = required
        End Sub

        Private Sub ReserveCharacters(additional As Long)
            Media?.Cancellation.ThrowIfCancellationRequested()
            Dim required = Math.Max(0, _budget.Characters + additional)
            If _limits IsNot Nothing Then
                HtmlExportMedia.CheckLimit(NameOf(_limits.MaxOutputCharacters), _limits.MaxOutputCharacters, required)
                CheckTotal(required + _budget.InlineCharacters, _limits)
            ElseIf _budget.InlineCharacters <> 0 Then
                CheckTotal(required + _budget.InlineCharacters, HtmlExportResourceLimits.Default)
            End If
            _budget.Characters = required
        End Sub

        Private Shared Sub CheckTotal(required As Long, limits As HtmlExportResourceLimits)
            HtmlExportMedia.CheckLimit(NameOf(limits.MaxTotalOutputCharacters), Math.Min(limits.MaxTotalOutputCharacters, Integer.MaxValue), required)
        End Sub

    End Class

End Namespace
