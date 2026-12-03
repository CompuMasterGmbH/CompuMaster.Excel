Namespace ExcelOps

    ''' <summary>Describes a stored Excel worksheet table.</summary>
    Public NotInheritable Class ExcelTableInfo
        ''' <summary>Creates a detached description of a worksheet table.</summary>
        ''' <param name="name">Name used by structured references.</param>
        ''' <param name="sheetName">Worksheet containing the table.</param>
        ''' <param name="address">Table range in local A1 notation.</param>
        ''' <param name="columnNames">Names of the table columns in order.</param>
        ''' <param name="styleName">Stored Excel table style name.</param>
        ''' <param name="showRowStripes">Whether the table uses alternating row shading.</param>
        ''' <param name="hasTotalsRow">Whether the last row is a totals row.</param>
        ''' <param name="hasHeaders">Whether the table has a visible header row.</param>
        ''' <param name="dataRowCount">Number of data rows, excluding a placeholder insertion row.</param>
        Friend Sub New(name As String, sheetName As String, address As String, columnNames As String(), styleName As String,
                       showRowStripes As Boolean, hasTotalsRow As Boolean, hasHeaders As Boolean, dataRowCount As Integer)
            Me.Name = name
            Me.SheetName = sheetName
            Me.Address = address
            Me.ColumnNames = Array.AsReadOnly(columnNames)
            Me.StyleName = styleName
            Me.ShowRowStripes = showRowStripes
            Me.HasTotalsRow = hasTotalsRow
            Me.HasHeaders = hasHeaders
            Me.DataRowCount = dataRowCount
        End Sub

        ''' <summary>Gets the name used by structured references.</summary>
        Public ReadOnly Property Name As String
        ''' <summary>Gets the worksheet containing the table.</summary>
        Public ReadOnly Property SheetName As String
        ''' <summary>Gets its range in local A1 notation.</summary>
        Public ReadOnly Property Address As String
        ''' <summary>Gets the table's column names in workbook order.</summary>
        Public ReadOnly Property ColumnNames As IReadOnlyList(Of String)
        ''' <summary>Gets the stored style name.</summary>
        Public ReadOnly Property StyleName As String
        ''' <summary>Gets whether alternating row shading is enabled.</summary>
        Public ReadOnly Property ShowRowStripes As Boolean
        ''' <summary>Gets whether the table has a totals row.</summary>
        Public ReadOnly Property HasTotalsRow As Boolean
        ''' <summary>Gets whether the table has a visible header row.</summary>
        Public ReadOnly Property HasHeaders As Boolean
        ''' <summary>Gets the number of data rows, excluding a placeholder insertion row.</summary>
        Public ReadOnly Property DataRowCount As Integer
    End Class

End Namespace
