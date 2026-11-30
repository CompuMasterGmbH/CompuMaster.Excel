Imports System.Xml.Linq

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        Private Shared Function IsChartLink(element As XElement) As Boolean
            Return element.Name = OpenXmlChartModel.ChartNamespace + "chart" OrElse
                   element.Name = OpenXmlExtendedChart.ChartExNamespace + "chart"
        End Function

        Private Shared Iterator Function ReadGroupedChartFrames(group As XElement, bounds As ChartRectangle) As IEnumerable(Of (Frame As XElement, Bounds As ChartRectangle))
            Dim drawingArt = OpenXmlChartModel.Art
            Dim transform = group.Element(DrawingNamespace + "grpSpPr")?.Element(drawingArt + "xfrm")
            Dim coordinateSpace = ReadGroupChartRectangle(transform, "chOff", "chExt")
            If coordinateSpace.Width <= 0 OrElse coordinateSpace.Height <= 0 Then
                Throw New NotSupportedException("The drawing group does not define a positive child coordinate space.")
            End If
            For Each child In group.Elements()
                If Not child.Descendants().Any(AddressOf IsChartLink) Then Continue For
                Dim isGroup = child.Name = DrawingNamespace + "grpSp"
                If Not isGroup AndAlso child.Name <> DrawingNamespace + "graphicFrame" Then
                    Throw New NotSupportedException("The drawing group contains an unsupported chart frame container.")
                End If
                Dim childTransform = If(isGroup, child.Element(DrawingNamespace + "grpSpPr")?.Element(drawingArt + "xfrm"),
                                        child.Element(DrawingNamespace + "xfrm"))
                Dim childBounds = ReadGroupChartRectangle(childTransform, "off", "ext")
                If childBounds.Width < 0 OrElse childBounds.Height < 0 Then Throw New NotSupportedException("The chart frame has a negative size.")
                If childBounds.Width = 0 OrElse childBounds.Height = 0 Then Continue For
                Dim scaleX = bounds.Width / coordinateSpace.Width
                Dim scaleY = bounds.Height / coordinateSpace.Height
                Dim placement As New ChartRectangle(bounds.X + (childBounds.X - coordinateSpace.X) * scaleX,
                                                    bounds.Y + (childBounds.Y - coordinateSpace.Y) * scaleY,
                                                    childBounds.Width * scaleX, childBounds.Height * scaleY)
                If isGroup Then
                    For Each frame In ReadGroupedChartFrames(child, placement)
                        Yield frame
                    Next
                Else
                    Yield (child, placement)
                End If
            Next
        End Function

        Private Shared Function ReadGroupChartRectangle(transform As XElement, offsetName As String, extentName As String) As ChartRectangle
            If transform Is Nothing Then Throw New NotSupportedException("The drawing group or chart frame has no transform.")
            If If(CType(transform.Attribute("rot"), Integer?), 0) <> 0 OrElse If(CType(transform.Attribute("flipH"), Boolean?), False) OrElse
               If(CType(transform.Attribute("flipV"), Boolean?), False) Then
                Throw New NotSupportedException("Rotated or flipped chart groups and frames are not supported.")
            End If
            Dim offset = transform.Element(OpenXmlChartModel.Art + offsetName)
            Dim extent = transform.Element(OpenXmlChartModel.Art + extentName)
            If offset Is Nothing OrElse extent Is Nothing Then Throw New NotSupportedException("The drawing group transform lacks an offset or extent.")
            Return New ChartRectangle(CDbl(offset.Attribute("x")), CDbl(offset.Attribute("y")),
                                      CDbl(extent.Attribute("cx")), CDbl(extent.Attribute("cy")))
        End Function
    End Class

End Namespace
