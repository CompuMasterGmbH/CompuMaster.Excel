Imports System.Globalization
Imports System.Text
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private ReadOnly _patterns As New Dictionary(Of XElement, String)
        Private ReadOnly _patternDefinitions As New List(Of (Id As String, Width As Integer, Height As Integer, Path As String,
                                                              Foreground As String, Background As String, ForegroundOpacity As Double,
                                                              BackgroundOpacity As Double))
        Private Shared ReadOnly DitherRanks As Integer(,) = {{0, 2}, {3, 1}}

        Private Function PatternPaint(pattern As XElement, fallback As String) As String
            Dim id As String = Nothing
            If _patterns.TryGetValue(pattern, id) Then Return "url(#" & id & ")"

            Dim tile = BuildPatternTile(CStr(pattern.Attribute("prst")))
            Dim foreground = pattern.Element(Art + "fgClr")?.Elements().FirstOrDefault()
            Dim background = pattern.Element(Art + "bgClr")?.Elements().FirstOrDefault()
            Dim ink = _chart.ResolveColor(foreground, If(fallback.StartsWith("#", StringComparison.Ordinal), fallback, _chart.Palette(1)))
            Dim paper = _chart.ResolveColor(background, _chart.Palette(0))
            If Not tile.HasValue Then Return paper

            id = "chart-pattern-" & (_patternDefinitions.Count + 1).ToString(CultureInfo.InvariantCulture)
            Dim shape = tile.Value
            _patterns.Add(pattern, id)
            _patternDefinitions.Add((id, shape.Width, shape.Height, shape.Path, ink, paper,
                                     GradientFraction(foreground?.Element(Art + "alpha")?.Attribute("val"), 1),
                                     GradientFraction(background?.Element(Art + "alpha")?.Attribute("val"), 1)))
            Return "url(#" & id & ")"
        End Function

        Private Sub DrawPatternDefinitions()
            If _patternDefinitions.Count = 0 Then Return
            Start("defs")
            For Each pattern In _patternDefinitions
                Dim width = pattern.Width.ToString(CultureInfo.InvariantCulture)
                Dim height = pattern.Height.ToString(CultureInfo.InvariantCulture)
                Start("pattern", "id", pattern.Id, "width", width, "height", height, "patternUnits", "userSpaceOnUse",
                      "shape-rendering", "crispEdges")
                Start("rect", "x", "0", "y", "0", "width", width, "height", height, "fill", pattern.Background,
                      "fill-opacity", N(pattern.BackgroundOpacity))
                _writer.WriteEndElement()
                Start("path", "d", pattern.Path, "fill", pattern.Foreground, "fill-opacity", N(pattern.ForegroundOpacity))
                _writer.WriteEndElement()
                _writer.WriteEndElement()
            Next
            _writer.WriteEndElement()
        End Sub

        Private Shared Function BuildPatternTile(preset As String) As (Width As Integer, Height As Integer, Path As String)?
            If String.IsNullOrEmpty(preset) Then Return Nothing
            Dim density As Integer
            If preset.StartsWith("pct", StringComparison.Ordinal) AndAlso
               Integer.TryParse(preset.Substring(3), NumberStyles.None, CultureInfo.InvariantCulture, density) AndAlso density > 0 AndAlso density < 100 Then
                Dim count = CInt(Math.Round(64 * density / 100.0, MidpointRounding.AwayFromZero))
                Return PatternTile(8, 8, Function(x, y) DitherRank(x, y) < count)
            End If
            Select Case preset
                Case "horz", "ltHorz", "dkHorz", "narHorz", "dashHorz", "vert", "ltVert", "dkVert", "narVert", "dashVert"
                    Dim period = If(preset.StartsWith("nar", StringComparison.Ordinal), 2,
                                    If(preset.StartsWith("lt", StringComparison.Ordinal) OrElse preset.StartsWith("dk", StringComparison.Ordinal), 4, 8))
                    Dim thickness = If(preset.StartsWith("dk", StringComparison.Ordinal), 2, 1)
                    Dim vertical = preset.EndsWith("vert", StringComparison.OrdinalIgnoreCase)
                    Dim dashed = preset.StartsWith("dash", StringComparison.Ordinal)
                    Return PatternTile(8, 8, Function(x, y) If(vertical, x, y) Mod period < thickness AndAlso
                                                           (Not dashed OrElse If(vertical, y, x) < 4))
                Case "dnDiag", "upDiag", "ltDnDiag", "ltUpDiag", "dkDnDiag", "dkUpDiag",
                     "wdDnDiag", "wdUpDiag", "dashDnDiag", "dashUpDiag"
                    Dim period = If(preset.StartsWith("lt", StringComparison.Ordinal), 4, 8)
                    Dim thickness = If(preset.StartsWith("wd", StringComparison.Ordinal), 3, If(preset.StartsWith("dk", StringComparison.Ordinal), 2, 1))
                    Dim upward = preset.IndexOf("upDiag", StringComparison.OrdinalIgnoreCase) >= 0
                    Dim dashed = preset.StartsWith("dash", StringComparison.Ordinal)
                    Return PatternTile(8, 8, Function(x, y) (x + If(upward, y, 8 - y)) Mod period < thickness AndAlso (Not dashed OrElse y < 4))
                Case "smGrid", "lgGrid", "cross"
                    Dim period = If(preset = "smGrid", 4, 8)
                    Return PatternTile(period, period, Function(x, y) x = 0 OrElse y = 0)
                Case "diagCross"
                    Return PatternTile(8, 8, Function(x, y) x = y OrElse (x + y) Mod 8 = 0)
                Case "smCheck", "lgCheck"
                    Dim block = If(preset = "smCheck", 2, 4)
                    Return PatternTile(block * 2, block * 2, Function(x, y) (x < block) = (y < block))
                Case "dotGrid"
                    Return PatternTile(8, 8, Function(x, y) (x = 0 AndAlso y Mod 2 = 0) OrElse (y = 0 AndAlso x Mod 2 = 0))
                Case "horzBrick"
                    Return PatternTile(8, 8, Function(x, y) y Mod 4 = 0 OrElse x = If(y < 4, 0, 4))
                Case "diagBrick"
                    Return PatternTile(8, 8, Function(x, y) (x + 8 - y) Mod 4 = 0 OrElse
                                                           ((x + y) Mod 8 = 0 AndAlso x < 4))
                Case "solidDmnd", "openDmnd", "dotDmnd"
                    Return PatternTile(8, 8, Function(x, y) DiamondInk(preset, x, y))
                Case "smConfetti"
                    Return PatternTile(8, 8, Function(x, y) (x * 3 + y * 5 + x * y) Mod 11 < 2)
                Case "lgConfetti"
                    Return PatternTile(8, 8, Function(x, y) (x < 2 AndAlso y < 2) OrElse (x >= 5 AndAlso y = 3) OrElse (y >= 6 AndAlso x = 3))
                Case "plaid"
                    Return PatternTile(8, 8, Function(x, y) (x < 3 AndAlso y < 3) OrElse
                                                           ((x < 3 OrElse y < 3) AndAlso (x + y) Mod 2 = 0))
                Case "sphere"
                    Return PatternTile(8, 8, Function(x, y) ((x - 3.5) ^ 2 + (y - 3.5) ^ 2) < 10 AndAlso (x + y >= 6 OrElse x = 2))
                Case "weave"
                    Return PatternTile(8, 8, Function(x, y) If((x < 4) = (y < 4), y Mod 4 < 2, x Mod 4 < 2))
                Case "trellis"
                    Return PatternTile(8, 8, Function(x, y) (x + y) Mod 8 < 2 OrElse
                                                           ((x + 8 - y) Mod 8 < 2 AndAlso (x + y) Mod 8 >= 4))
                Case "divot"
                    Return PatternTile(8, 8, Function(x, y) (y = 2 AndAlso (x = 1 OrElse x = 3)) OrElse (y = 3 AndAlso x = 2) OrElse
                                                           (y = 6 AndAlso (x = 5 OrElse x = 7)) OrElse (y = 7 AndAlso x = 6))
                Case "shingle"
                    Return PatternTile(8, 8, Function(x, y) y = 4 OrElse (y < 4 AndAlso (x = y OrElse x = 7 - y)) OrElse
                                                           (y > 4 AndAlso (x = y - 4 OrElse x = 11 - y)))
                Case "wave"
                    Return PatternTile(8, 8, Function(x, y) y Mod 4 = CInt(Math.Round(1.5 + Math.Sin(x * Math.PI / 4))))
                Case "zigZag"
                    Return PatternTile(8, 8, Function(x, y) y Mod 4 = (If(x <= 4, x, 8 - x)) Mod 4)
            End Select
            Return Nothing
        End Function

        Private Shared Function DiamondInk(preset As String, x As Integer, y As Integer) As Boolean
            Dim distance = Math.Abs(x - 4) + Math.Abs(y - 4)
            If preset = "solidDmnd" Then Return distance <= 3
            Return distance = 4 AndAlso (preset = "openDmnd" OrElse x Mod 2 = 0)
        End Function

        Private Shared Function PatternTile(width As Integer, height As Integer,
                                            ink As Func(Of Integer, Integer, Boolean)) As (Width As Integer, Height As Integer, Path As String)
            Dim data As New StringBuilder
            For y = 0 To height - 1
                For x = 0 To width - 1
                    If Not ink(x, y) Then Continue For
                    data.Append("M").Append(x).Append(" ").Append(y).Append("h1v1h-1z")
                Next
            Next
            Return (width, height, data.ToString())
        End Function

        Private Shared Function DitherRank(x As Integer, y As Integer) As Integer
            Dim rank = 0
            For bit = 0 To 2
                rank = rank * 4 + DitherRanks(y And 1, x And 1)
                x >>= 1
                y >>= 1
            Next
            Return rank
        End Function
    End Class
End Namespace
