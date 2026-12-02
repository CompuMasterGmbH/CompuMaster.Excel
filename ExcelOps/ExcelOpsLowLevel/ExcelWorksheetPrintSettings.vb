Namespace ExcelOps

    ''' <summary>Describes the stored print settings of an Excel worksheet.</summary>
    ''' <remarks>Unspecified properties are retained when used as an editing patch.</remarks>
    Public NotInheritable Class ExcelWorksheetPrintSettings
        ''' <summary>Gets or sets the sheet-qualified Excel print area expression.</summary>
        ''' <remarks>Use an empty string to remove the print area.</remarks>
        Public Property PrintArea As String

        ''' <summary>Gets or sets the sheet-qualified Excel repeating rows and columns expression.</summary>
        ''' <remarks>Use an empty string to remove the repeating titles.</remarks>
        Public Property PrintTitles As String

        ''' <summary>Gets or sets the saved Excel paper size identifier.</summary>
        Public Property PaperSize As UInteger?

        ''' <summary>Gets or sets whether to print in landscape orientation.</summary>
        Public Property Landscape As Boolean?

        ''' <summary>Gets or sets the saved print zoom from 10 through 400 percent.</summary>
        Public Property Scale As UInteger?

        ''' <summary>Gets or sets whether Excel scales the print layout to fit a page count.</summary>
        Public Property FitToPage As Boolean?

        ''' <summary>Gets or sets the number of pages wide, or zero for automatic width.</summary>
        Public Property FitToWidth As UInteger?

        ''' <summary>Gets or sets the number of pages high, or zero for automatic height.</summary>
        Public Property FitToHeight As UInteger?

        ''' <summary>Gets or sets whether Excel prints across columns before continuing down rows.</summary>
        Public Property PrintAcrossThenDown As Boolean?

        ''' <summary>Gets or sets the left margin in inches.</summary>
        Public Property LeftMargin As Double?
        ''' <summary>Gets or sets the right margin in inches.</summary>
        Public Property RightMargin As Double?
        ''' <summary>Gets or sets the top margin in inches.</summary>
        Public Property TopMargin As Double?
        ''' <summary>Gets or sets the bottom margin in inches.</summary>
        Public Property BottomMargin As Double?
        ''' <summary>Gets or sets the header margin in inches.</summary>
        Public Property HeaderMargin As Double?
        ''' <summary>Gets or sets the footer margin in inches.</summary>
        Public Property FooterMargin As Double?

        ''' <summary>Gets or sets the Excel control string for the ordinary page header.</summary>
        Public Property Header As String
        ''' <summary>Gets or sets the Excel control string for the ordinary page footer.</summary>
        Public Property Footer As String

        ''' <summary>Gets or sets whether to print gridlines.</summary>
        Public Property Gridlines As Boolean?
        ''' <summary>Gets or sets whether to print row and column headings.</summary>
        Public Property Headings As Boolean?
        ''' <summary>Gets or sets whether to center the printed range horizontally.</summary>
        Public Property CenterHorizontally As Boolean?
        ''' <summary>Gets or sets whether to center the printed range vertically.</summary>
        Public Property CenterVertically As Boolean?

        ''' <summary>Gets or sets zero-based indexes of rows where a manual break starts a new page.</summary>
        Public Property RowBreaks As IReadOnlyList(Of Integer)
        ''' <summary>Gets or sets zero-based indexes of columns where a manual break starts a new page.</summary>
        Public Property ColumnBreaks As IReadOnlyList(Of Integer)
    End Class

End Namespace
