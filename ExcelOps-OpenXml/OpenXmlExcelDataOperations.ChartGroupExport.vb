Imports System.Globalization
Imports System.Text
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        Private Shared Function IsChartLink(element As XElement) As Boolean
            Return element.Name = ChartNamespace + "chart" OrElse element.Name = OpenXmlExtendedChart.ChartExNamespace + "chart"
        End Function

        Private Shared Function ReadChartFrames(anchor As XElement, bounds As ChartRectangle) As IEnumerable(Of (Frame As XElement, Placement As ChartPlacement))
            Dim group = anchor.Element(DrawingNamespace + "grpSp")
            If group IsNot Nothing Then Return ReadGroupedChartFrames(group, bounds, ChartTransform.Identity)
            Dim frameTransform = anchor.Descendants(DrawingNamespace + "graphicFrame").FirstOrDefault()?.Element(DrawingNamespace + "xfrm")
            Return {(anchor, PlaceChartFrame(bounds, frameTransform, ChartTransform.Identity))}
        End Function

        Private Shared Iterator Function ReadGroupedChartFrames(group As XElement, bounds As ChartRectangle,
                                                                 parent As ChartTransform) As IEnumerable(Of (Frame As XElement, Placement As ChartPlacement))
            Dim transform = group.Element(DrawingNamespace + "grpSpPr")?.Element(Art + "xfrm")
            Dim coordinateSpace = ReadGroupChartRectangle(transform, "chOff", "chExt")
            If coordinateSpace.Width <= 0 OrElse coordinateSpace.Height <= 0 Then
                Throw New NotSupportedException("The drawing group does not define a positive child coordinate space.")
            End If
            Dim sx = bounds.Width / coordinateSpace.Width
            Dim sy = bounds.Height / coordinateSpace.Height
            Dim projection As New ChartTransform(sx, 0, 0, sy, bounds.X - coordinateSpace.X * sx, bounds.Y - coordinateSpace.Y * sy)
            projection = projection.FollowedBy(ChartOrientation(transform, bounds)).FollowedBy(parent)
            For Each member As XElement In group.Elements()
                If Not member.Descendants().Any(AddressOf IsChartLink) Then Continue For
                Dim isGroup = member.Name = DrawingNamespace + "grpSp"
                If Not isGroup AndAlso member.Name <> DrawingNamespace + "graphicFrame" Then
                    Throw New NotSupportedException("The drawing group contains an unsupported chart frame container.")
                End If
                Dim childTransform = If(isGroup, member.Element(DrawingNamespace + "grpSpPr")?.Element(Art + "xfrm"),
                                        member.Element(DrawingNamespace + "xfrm"))
                Dim childBounds = ReadGroupChartRectangle(childTransform, "off", "ext")
                If childBounds.Width < 0 OrElse childBounds.Height < 0 Then Throw New NotSupportedException("The chart frame has a negative size.")
                If childBounds.Width = 0 OrElse childBounds.Height = 0 Then Continue For
                If isGroup Then
                    For Each frame In ReadGroupedChartFrames(member, childBounds, projection)
                        Yield frame
                    Next
                Else
                    Yield (member, PlaceChartFrame(childBounds, childTransform, projection))
                End If
            Next
        End Function

        Private Shared Function PlaceChartFrame(bounds As ChartRectangle, transform As XElement, parent As ChartTransform) As ChartPlacement
            Dim origin As New ChartTransform(1, 0, 0, 1, bounds.X, bounds.Y)
            Return New ChartPlacement(bounds.Width, bounds.Height, origin.FollowedBy(ChartOrientation(transform, bounds)).FollowedBy(parent))
        End Function

        Private Shared Function ChartOrientation(transform As XElement, bounds As ChartRectangle) As ChartTransform
            Dim rotation = If(CType(transform?.Attribute("rot"), Integer?), 0) Mod 21600000
            Dim flipX = If(If(CType(transform?.Attribute("flipH"), Boolean?), False), -1.0, 1.0)
            Dim flipY = If(If(CType(transform?.Attribute("flipV"), Boolean?), False), -1.0, 1.0)
            If rotation = 0 AndAlso flipX = 1 AndAlso flipY = 1 Then Return ChartTransform.Identity
            Dim radians = rotation / 10800000.0 * Math.PI
            Dim cosine = Math.Round(Math.Cos(radians), 14)
            Dim sine = Math.Round(Math.Sin(radians), 14)
            Dim cx = bounds.X + bounds.Width / 2
            Dim cy = bounds.Y + bounds.Height / 2
            Return New ChartTransform(cosine * flipX, sine * flipX, -sine * flipY, cosine * flipY,
                                      cx - cosine * flipX * cx + sine * flipY * cy,
                                      cy - sine * flipX * cx - cosine * flipY * cy)
        End Function

        Private Shared Function ReadGroupChartRectangle(transform As XElement, offsetName As String, extentName As String) As ChartRectangle
            If transform Is Nothing Then Throw New NotSupportedException("The drawing group or chart frame has no transform.")
            Dim offset = transform.Element(Art + offsetName)
            Dim extent = transform.Element(Art + extentName)
            If offset Is Nothing OrElse extent Is Nothing Then Throw New NotSupportedException("The drawing group transform lacks an offset or extent.")
            Return New ChartRectangle(CDbl(offset.Attribute("x")), CDbl(offset.Attribute("y")),
                                      CDbl(extent.Attribute("cx")), CDbl(extent.Attribute("cy")))
        End Function

        Private Structure ChartTransform
            Friend Shared ReadOnly Identity As New ChartTransform(1, 0, 0, 1, 0, 0)
            Friend ReadOnly A, B, C, D, X, Y As Double

            Friend Sub New(a As Double, b As Double, c As Double, d As Double, x As Double, y As Double)
                Me.A = a
                Me.B = b
                Me.C = c
                Me.D = d
                Me.X = x
                Me.Y = y
            End Sub

            Friend Function FollowedBy(nextTransform As ChartTransform) As ChartTransform
                Return New ChartTransform(
                    nextTransform.A * A + nextTransform.C * B, nextTransform.B * A + nextTransform.D * B,
                    nextTransform.A * C + nextTransform.C * D, nextTransform.B * C + nextTransform.D * D,
                    nextTransform.A * X + nextTransform.C * Y + nextTransform.X,
                    nextTransform.B * X + nextTransform.D * Y + nextTransform.Y)
            End Function
        End Structure

        Private Structure ChartPlacement
            Friend ReadOnly Bounds As ChartRectangle
            Friend ReadOnly Width, Height As Double
            Private ReadOnly _svgTransform As String

            Friend Sub New(width As Double, height As Double, transform As ChartTransform)
                Dim uX = transform.A * width
                Dim uY = transform.B * width
                Dim vX = transform.C * height
                Dim vY = transform.D * height
                Dim left = Math.Min(0, uX) + Math.Min(0, vX)
                Dim top = Math.Min(0, uY) + Math.Min(0, vY)
                Bounds = New ChartRectangle(transform.X + left, transform.Y + top, Math.Abs(uX) + Math.Abs(vX), Math.Abs(uY) + Math.Abs(vY))
                Me.Width = Math.Sqrt(uX * uX + uY * uY)
                Me.Height = Math.Sqrt(vX * vX + vY * vY)
                If uX > 0 AndAlso vY > 0 AndAlso Math.Abs(uY) < 0.00000001 AndAlso Math.Abs(vX) < 0.00000001 Then Return
                _svgTransform = "matrix(" & String.Join(" ", {uX / Me.Width, uY / Me.Width, vX / Me.Height, vY / Me.Height, -left, -top}.
                    Select(AddressOf SvgNumber)) & ")"
            End Sub

            Friend Function Apply(svg As Byte()) As Byte()
                If _svgTransform Is Nothing Then Return svg
                Dim root = XElement.Parse(Encoding.UTF8.GetString(svg))
                Dim widthText = SvgNumber(Bounds.Width)
                Dim heightText = SvgNumber(Bounds.Height)
                root.SetAttributeValue("width", widthText)
                root.SetAttributeValue("height", heightText)
                root.SetAttributeValue("viewBox", "0 0 " & widthText & " " & heightText)
                Dim svgNamespace = root.Name.Namespace
                Dim drawing As New XElement(svgNamespace + "g", New XAttribute("transform", _svgTransform),
                                            New XAttribute("clip-path", "url(#chart-frame-clip)"))
                For Each element In root.Elements().Where(Function(node) node.Name.LocalName <> "title" AndAlso node.Name.LocalName <> "desc").ToArray()
                    element.Remove()
                    drawing.Add(element)
                Next
                root.Add(New XElement(svgNamespace + "defs", New XElement(svgNamespace + "clipPath",
                    New XAttribute("id", "chart-frame-clip"), New XElement(svgNamespace + "rect",
                    New XAttribute("width", SvgNumber(Width)), New XAttribute("height", SvgNumber(Height))))), drawing)
                Return Encoding.UTF8.GetBytes(root.ToString(SaveOptions.DisableFormatting))
            End Function

            Private Shared Function SvgNumber(value As Double) As String
                If Math.Abs(value) < 0.00000000005 Then Return "0"
                Return value.ToString("0.##########", CultureInfo.InvariantCulture)
            End Function
        End Structure
    End Class

End Namespace
