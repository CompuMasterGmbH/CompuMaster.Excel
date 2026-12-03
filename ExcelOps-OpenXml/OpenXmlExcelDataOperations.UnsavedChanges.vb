Imports DocumentFormat.OpenXml.Drawing
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private _hasUnsavedChanges As Boolean
        Private _workbookPartChanged As Boolean
        Private _chartCachesDiscarded As Boolean
        Private _calculationChainNeedsReplacement As Boolean
        Private _pendingStyles As Stylesheet
        Private _pendingTheme As Theme

        ''' <inheritdoc/>
        ''' <remarks>Tracks package edits after opening or creating a workbook. Saving the current workbook
        ''' clears the flag. The saved package can retain edits since the source snapshot even after the flag is cleared.</remarks>
        Public Overrides ReadOnly Property HasUnsavedChanges As Boolean?
            Get
                Using LockWorkbookOperation()
                    If IsClosed Then Return Nothing
                    Return _hasUnsavedChanges
                End Using
            End Get
        End Property

        Private Sub MarkUnsaved()
            _hasUnsavedChanges = True
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub OnSaved()
            _hasUnsavedChanges = False
        End Sub

        ' These fields describe how to serialize changes relative to the source package. Their state can
        ' live across several saves. A second edit to the same part must still mark the workbook dirty.
        Private Property _workbookChanged As Boolean
            Get
                Return _workbookPartChanged
            End Get
            Set(value As Boolean)
                _workbookPartChanged = value
                If value Then MarkUnsaved()
            End Set
        End Property

        Private Property _discardSavedChartCaches As Boolean
            Get
                Return _chartCachesDiscarded
            End Get
            Set(value As Boolean)
                If value AndAlso Not _chartCachesDiscarded Then MarkUnsaved()
                _chartCachesDiscarded = value
            End Set
        End Property

        Private Property _calculationChainInvalid As Boolean
            Get
                Return _calculationChainNeedsReplacement
            End Get
            Set(value As Boolean)
                If value AndAlso Not _calculationChainNeedsReplacement Then MarkUnsaved()
                _calculationChainNeedsReplacement = value
            End Set
        End Property

        Private Property _editedStyles As Stylesheet
            Get
                Return _pendingStyles
            End Get
            Set(value As Stylesheet)
                _pendingStyles = value
                If value IsNot Nothing Then MarkUnsaved()
            End Set
        End Property

        Private Property _editedTheme As Theme
            Get
                Return _pendingTheme
            End Get
            Set(value As Theme)
                _pendingTheme = value
                If value IsNot Nothing Then MarkUnsaved()
            End Set
        End Property

        Private NotInheritable Class ChangedPartSet(Of T)
            Inherits HashSet(Of T)

            Private ReadOnly _onChange As Action

            Friend Sub New(onChange As Action)
                _onChange = onChange
            End Sub

            Friend Shadows Function Add(item As T) As Boolean
                Dim added = MyBase.Add(item)
                _onChange()
                Return added
            End Function
        End Class

        Private NotInheritable Class ChangedPartDictionary(Of TKey, TValue)
            Inherits Dictionary(Of TKey, TValue)

            Private ReadOnly _onChange As Action

            Friend Sub New(onChange As Action)
                _onChange = onChange
            End Sub

            Default Friend Shadows Property Item(key As TKey) As TValue
                Get
                    Return MyBase.Item(key)
                End Get
                Set(value As TValue)
                    MyBase.Item(key) = value
                    _onChange()
                End Set
            End Property
        End Class

    End Class

End Namespace
