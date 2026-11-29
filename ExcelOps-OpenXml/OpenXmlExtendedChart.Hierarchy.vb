Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlExtendedChart
        Private Shared Function BuildHierarchy(series As SeriesData) As HierarchyNode
            Dim root As New HierarchyNode(String.Empty)
            Dim source = If(series.Levels.Length = 0, {Enumerable.Range(0, series.Values.Length).Select(AddressOf series.Category).ToArray()}, series.Levels)
            If source.Length > 64 Then Throw New NotSupportedException("The chart hierarchy has more than 64 levels.")
            Dim parents(source.Length - 1) As String
            For index = 0 To series.Values.Length - 1
                Dim current = root
                Dim size = series.Values(index).GetValueOrDefault()
                For level = 0 To source.Length - 1
                    Dim label = If(index < source(level).Length, source(level)(index), Nothing)
                    If String.IsNullOrEmpty(label) AndAlso level < source.Length - 1 Then
                        label = parents(level)
                    ElseIf label <> parents(level) Then
                        parents(level) = label
                        Array.Clear(parents, level + 1, parents.Length - level - 1)
                    End If
                    If size <= 0 OrElse String.IsNullOrEmpty(label) Then Continue For
                    Dim child As HierarchyNode = Nothing
                    If Not current.Lookup.TryGetValue(label, child) Then
                        child = New HierarchyNode(label)
                        current.Children.Add(child)
                        current.Lookup.Add(label, child)
                    End If
                    current = child
                Next
                If size > 0 Then current.Value += size
            Next
            root.SumValues()
            If Double.IsInfinity(root.Value) Then Throw New NotSupportedException("The chart hierarchy exceeds the numeric range.")
            Return root
        End Function

        Private Shared Sub DrawTreemap(target As XElement, root As HierarchyNode, bounds As Box, palette As String())
            DrawTreemapChildren(target, root.Children.ToArray(), 0, root.Children.Count, bounds, palette, Nothing, 0)
        End Sub

        Private Shared Sub DrawTreemapChildren(target As XElement, nodes As HierarchyNode(), first As Integer, count As Integer, bounds As Box,
                                                palette As String(), inheritedColor As String, depth As Integer)
            If count = 0 OrElse bounds.Width <= 0.01 OrElse bounds.Height <= 0.01 Then Return
            If count = 1 Then
                Dim current = nodes(first)
                Dim color = If(inheritedColor, Accent(palette, first))
                If depth > 0 Then color = OpenXmlExcelDataOperations.ApplyChartTint(color, 0.1 + 0.35 * (first Mod 5) / 4.0)
                Rectangle(target, bounds, color, "#FFFFFF")
                Dim labelFits = bounds.Width > Math.Min(current.Name.Length * 6, 120) AndAlso bounds.Height > 18
                If labelFits Then WriteLabel(target, bounds.Left + 4, bounds.Top + 15, current.Name, "start", 11, "#FFFFFF")
                If current.Children.Count > 0 Then
                    Dim labelHeight = If(labelFits, 18.0, 0)
                    Dim childBounds As New Box(bounds.Left, bounds.Top + labelHeight, bounds.Width, bounds.Height - labelHeight)
                    DrawTreemapChildren(target, current.Children.ToArray(), 0, current.Children.Count, childBounds, palette, color, depth + 1)
                End If
                Return
            End If

            Dim total = 0.0
            For index = first To first + count - 1
                total += nodes(index).Value
            Next
            If total <= 0 Then Return
            Dim cutCount = 1
            Dim share = nodes(first).Value
            While cutCount < count - 1 AndAlso share + nodes(first + cutCount).Value / 2 < total / 2
                share += nodes(first + cutCount).Value
                cutCount += 1
            End While
            ' Split the longer side. The two areas maintain the ratio of the sums of their leaf values.
            share /= total
            Dim a As Box
            Dim b As Box
            If bounds.Width >= bounds.Height Then
                Dim width = bounds.Width * share
                a = New Box(bounds.Left, bounds.Top, width, bounds.Height)
                b = New Box(bounds.Left + width, bounds.Top, bounds.Width - width, bounds.Height)
            Else
                Dim height = bounds.Height * share
                a = New Box(bounds.Left, bounds.Top, bounds.Width, height)
                b = New Box(bounds.Left, bounds.Top + height, bounds.Width, bounds.Height - height)
            End If
            DrawTreemapChildren(target, nodes, first, cutCount, a, palette, inheritedColor, depth)
            DrawTreemapChildren(target, nodes, first + cutCount, count - cutCount, b, palette, inheritedColor, depth)
        End Sub

        Private Shared Sub DrawSunburst(target As XElement, root As HierarchyNode, bounds As Box, palette As String())
            If root.Children.Count = 0 Then Return
            Dim depth = root.Depth()
            Dim radius = Math.Min(bounds.Width, bounds.Height) / 2
            Dim ring = radius / Math.Max(1, depth)
            Dim x = bounds.Left + bounds.Width / 2
            Dim y = bounds.Top + bounds.Height / 2
            DrawSunburstChildren(target, root, x, y, ring, 0, -Math.PI / 2, Math.PI * 1.5, palette, Nothing)
        End Sub

        Private Shared Sub DrawSunburstChildren(target As XElement, parent As HierarchyNode, x As Double, y As Double, ring As Double,
                                                 depth As Integer, start As Double, finish As Double, palette As String(), inheritedColor As String)
            If parent.Value <= 0 Then Return
            Dim angle = start
            For index = 0 To parent.Children.Count - 1
                Dim child = parent.Children(index)
                Dim ending = angle + (finish - start) * child.Value / parent.Value
                Dim baseColor = If(inheritedColor, Accent(palette, index))
                Dim color = If(depth = 0, baseColor, OpenXmlExcelDataOperations.ApplyChartTint(baseColor, 0.12 + 0.32 * (index Mod 5) / 4.0))
                Dim inner = depth * ring
                Dim outer = (depth + 1) * ring
                If ending - angle > 0.0000001 Then
                    Dim pathData = SectorPath(x, y, inner, outer, angle, ending)
                    target.Add(New XElement(Svg + "path", New XAttribute("d", pathData), New XAttribute("fill", color), New XAttribute("stroke", "#FFFFFF")))
                    If ring > 13 AndAlso (ending - angle) * (inner + outer) / 2 > child.Name.Length * 5 Then
                        Dim halfway = (angle + ending) / 2
                        Dim r = (inner + outer) / 2
                        WriteLabel(target, x + Math.Cos(halfway) * r, y + Math.Sin(halfway) * r + 4, child.Name, color:="#FFFFFF", size:=10)
                    End If
                End If
                DrawSunburstChildren(target, child, x, y, ring, depth + 1, angle, ending, palette, baseColor)
                angle = ending
            Next
        End Sub

        Private Shared Function SectorPath(x As Double, y As Double, inner As Double, outer As Double, start As Double, finish As Double) As String
            Dim outerPath = "M" & CirclePoint(x, y, outer, start) & CircleArc(x, y, outer, start, finish, True)
            If inner <= 0 Then Return outerPath & $" L{N(x)} {N(y)} Z"
            Return outerPath & " L" & CirclePoint(x, y, inner, finish) & CircleArc(x, y, inner, finish, start, False) & " Z"
        End Function

        Private Shared Function CircleArc(x As Double, y As Double, radius As Double, start As Double, finish As Double, forward As Boolean) As String
            Dim mid = (start + finish) / 2
            Dim command = $" A{N(radius)} {N(radius)} 0 0 {If(forward, 1, 0)} "
            Return command & CirclePoint(x, y, radius, mid) & command & CirclePoint(x, y, radius, finish)
        End Function

        Private Shared Function CirclePoint(x As Double, y As Double, radius As Double, angle As Double) As String
            Return N(x + Math.Cos(angle) * radius) & " " & N(y + Math.Sin(angle) * radius)
        End Function

        Private NotInheritable Class HierarchyNode
            Friend ReadOnly Name As String
            Friend ReadOnly Children As New List(Of HierarchyNode)
            Friend ReadOnly Lookup As New Dictionary(Of String, HierarchyNode)(StringComparer.Ordinal)
            Friend Value As Double

            Friend Sub New(name As String)
                Me.Name = name
            End Sub

            Friend Sub SumValues()
                For Each branch In Children
                    branch.SumValues()
                    Value += branch.Value
                Next
            End Sub

            Friend Function Depth() As Integer
                Return If(Children.Count = 0, 0, Children.Max(Function(child) child.Depth()) + 1)
            End Function
        End Class
    End Class
End Namespace
