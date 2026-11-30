Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Text

Namespace ExcelOps

    Friend NotInheritable Class NaturalEarthChartCountries
        Implements IChartMapRegionSource

        Friend Shared ReadOnly Instance As New NaturalEarthChartCountries()
        Private Shared ReadOnly Countries As New Lazy(Of Dictionary(Of String, List(Of Country)))(AddressOf LoadCountries)

        Private Sub New()
        End Sub

        ''' <inheritdoc/>
        Public Function GetBoundaries(regionLevels As IReadOnlyList(Of String)) As IEnumerable(Of IReadOnlyList(Of (X As Double, Y As Double))) _
            Implements IChartMapRegionSource.GetBoundaries
            If regionLevels.Count < 1 OrElse regionLevels.Count > 2 Then Return Nothing
            Dim matches As List(Of Country) = Nothing
            If Countries.Value.TryGetValue(regionLevels(0), matches) Then
                Return UniqueBoundary(matches, If(regionLevels.Count = 2, regionLevels(1), Nothing))
            End If
            If regionLevels.Count = 2 AndAlso Countries.Value.TryGetValue(regionLevels(1), matches) Then
                Return UniqueBoundary(matches, regionLevels(0))
            End If
            Return Nothing
        End Function

        Private Shared Function UniqueBoundary(candidates As IEnumerable(Of Country), continent As String) As IEnumerable(Of IReadOnlyList(Of (X As Double, Y As Double)))
            Dim matches = candidates.Where(Function(country) continent Is Nothing OrElse
                             String.Equals(country.Continent, continent, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray()
            Return If(matches.Length = 1, matches(0).Rings.Cast(Of IReadOnlyList(Of (X As Double, Y As Double)))(), Nothing)
        End Function

        Private Shared Function LoadCountries() As Dictionary(Of String, List(Of Country))
            Dim result As New Dictionary(Of String, List(Of Country))(StringComparer.OrdinalIgnoreCase)
            Using resource = GetType(NaturalEarthChartCountries).Assembly.GetManifestResourceStream("CompuMaster.Excel.OpenXml.ChartCountries.tsv.gz"),
                  compressed As New GZipStream(resource, CompressionMode.Decompress),
                  reader As New StreamReader(compressed, Encoding.UTF8)
                Do
                    Dim row = reader.ReadLine()
                    If row Is Nothing Then Exit Do
                    Dim cells = row.Split(ChrW(9))
                    Dim rings = cells(2).Split("|"c).Select(Function(ring) ring.Split(" "c).Select(AddressOf Coordinate).ToArray()).ToArray()
                    Dim country As New Country With {.Continent = cells(0), .Rings = rings}
                    For Each name In cells(1).Split("|"c).Distinct(StringComparer.OrdinalIgnoreCase)
                        Dim matches As List(Of Country) = Nothing
                        If Not result.TryGetValue(name, matches) Then
                            matches = New List(Of Country)
                            result.Add(name, matches)
                        End If
                        matches.Add(country)
                    Next
                Loop
            End Using
            Return result
        End Function

        Private Shared Function Coordinate(point As String) As (X As Double, Y As Double)
            Dim parts = point.Split(","c)
            Return (Double.Parse(parts(0), CultureInfo.InvariantCulture), Double.Parse(parts(1), CultureInfo.InvariantCulture))
        End Function

        Private Structure Country
            Friend Continent As String
            Friend Rings As (X As Double, Y As Double)()()
        End Structure
    End Class
End Namespace
