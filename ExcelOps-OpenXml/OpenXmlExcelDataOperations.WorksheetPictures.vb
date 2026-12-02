Imports System.IO
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml.Packaging

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        Private Shared ReadOnly DrawingArtNamespace As XNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main"

        Private NotInheritable Class WorksheetPicture
            Friend Part As ImagePart
            Friend Anchor As ChartRectangle
            Friend Bounds As ChartRectangle
            Friend Name As String
            Friend AlternativeText As String
            Friend Order As Integer
            Friend Crop As (Left As Double, Top As Double, Right As Double, Bottom As Double)
            Friend Rotation As Double
            Friend FlipX As Boolean
            Friend FlipY As Boolean
        End Class

        Private Shared Function ReadWorksheetDrawing(drawing As DrawingsPart) As XElement
            ' Use the live drawing tree, including changes in the open workbook that have yet to be saved.
            Using reader = XmlReader.Create(New StringReader(drawing.WorksheetDrawing.OuterXml), ChartXmlSettings())
                Return XElement.Load(reader)
            End Using
        End Function

        Private Shared Iterator Function ReadWorksheetPictures(drawing As DrawingsPart, grid As ChartGrid,
                                                                sheetName As String, viewport As ChartRectangle,
                                                                Optional onUnsupported As Action(Of String, Exception) = Nothing) As IEnumerable(Of WorksheetPicture)
            If drawing Is Nothing Then Return
            Dim order = 0
            For Each anchor In ReadWorksheetDrawing(drawing).Elements()
                order += 1
                Dim picture = anchor.Descendants(DrawingNamespace + "pic").FirstOrDefault()
                If picture Is Nothing Then Continue For
                Dim properties = picture.Element(DrawingNamespace + "nvPicPr")?.Element(DrawingNamespace + "cNvPr")
                If If(CType(properties?.Attribute("hidden"), Boolean?), False) Then Continue For
                Dim name = If(CStr(properties?.Attribute("name")), $"Picture {order}")
                Dim result As WorksheetPicture
                Try
                    Dim bounds = ReadChartAnchor(anchor, grid)
                    If Not bounds.HasValue Then Continue For
                    Dim transform = picture.Element(DrawingNamespace + "spPr")?.Element(DrawingArtNamespace + "xfrm")
                    Dim projected = PlaceChartFrame(bounds.Value, transform, ChartTransform.Identity).Bounds
                    If Not projected.Intersects(viewport) Then Continue For
                    If picture.Parent IsNot anchor Then
                        Throw New NotSupportedException("Pictures in drawing groups or alternate containers are not supported.")
                    End If
                    Dim fill = picture.Element(DrawingNamespace + "blipFill")
                    Dim blip = fill?.Element(DrawingArtNamespace + "blip")
                    Dim id = CStr(blip?.Attribute(RelationshipNamespace + "embed"))
                    If String.IsNullOrEmpty(id) Then
                        Throw New NotSupportedException("The picture requires an embedded image relationship. Linked images cannot be exported.")
                    End If
                    Dim related As OpenXmlPart = Nothing
                    If Not drawing.TryGetPartById(id, related) OrElse Not TypeOf related Is ImagePart Then
                        Throw New NotSupportedException("The embedded relationship does not resolve to an image part.")
                    End If
                    If fill.Element(DrawingArtNamespace + "tile") IsNot Nothing Then
                        Throw New NotSupportedException("Tiled picture fills are not supported.")
                    End If
                    Dim source = fill.Element(DrawingArtNamespace + "srcRect")
                    Dim crop = (Left:=ReadPictureCrop(source, "l"), Top:=ReadPictureCrop(source, "t"),
                                Right:=ReadPictureCrop(source, "r"), Bottom:=ReadPictureCrop(source, "b"))
                    If crop.Left + crop.Right >= 1 OrElse crop.Top + crop.Bottom >= 1 Then
                        Throw New NotSupportedException("The source crop does not leave a positive image area.")
                    End If
                    result = New WorksheetPicture With {
                        .Part = DirectCast(related, ImagePart),
                        .Anchor = bounds.Value,
                        .Bounds = projected,
                        .Name = name,
                        .AlternativeText = If(CStr(properties?.Attribute("descr")), If(CStr(properties?.Attribute("title")), name)),
                        .Order = order,
                        .Crop = crop,
                        .Rotation = (If(CType(transform?.Attribute("rot"), Integer?), 0) Mod 21600000) / 60000.0,
                        .FlipX = If(CType(transform?.Attribute("flipH"), Boolean?), False),
                        .FlipY = If(CType(transform?.Attribute("flipV"), Boolean?), False)
                    }
                Catch ex As NotSupportedException
                    Dim message = $"Unable to read picture '{name}' on sheet '{sheetName}': {ex.Message}"
                    If onUnsupported Is Nothing Then Throw New NotSupportedException(message, ex)
                    onUnsupported(message, ex)
                    Continue For
                End Try
                Yield result
            Next
        End Function

        Private Shared Function ReadPictureCrop(source As XElement, side As String) As Double
            Dim value = If(CType(source?.Attribute(side), Integer?), 0)
            If Math.Abs(CLng(value)) > 100000L Then Throw New NotSupportedException("The picture crop exceeds the supported percentage range.")
            Return value / 100000.0
        End Function
    End Class

End Namespace
