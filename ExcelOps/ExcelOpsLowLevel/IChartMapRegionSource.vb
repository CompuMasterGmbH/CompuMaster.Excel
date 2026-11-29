Option Explicit On
Option Strict On

Namespace ExcelOps
    ''' <summary>Supplies local boundaries for geographical chart regions.</summary>
    Public Interface IChartMapRegionSource
        ''' <summary>Gets the boundaries of a region identified by workbook category labels.</summary>
        ''' <param name="regionHierarchy">The nonblank region labels ordered from the broadest to the most specific.</param>
        ''' <returns>Closed or unclosed polygon rings in a common projected coordinate system with the Y axis pointing up.</returns>
        ''' <remarks>Return an empty sequence for an unknown region. Rings for one region use the even-odd fill rule so interior rings can define holes.</remarks>
        Function GetBoundaries(regionHierarchy As IReadOnlyList(Of String)) As IEnumerable(Of IReadOnlyList(Of (X As Double, Y As Double)))
    End Interface
End Namespace
