Imports System.Globalization
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Shared ReadOnly MarkerRelationship As XNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        Private Const XlinkNamespace As String = "http://www.w3.org/1999/xlink"
        Private ReadOnly _pictureIds As New Dictionary(Of String, String)(StringComparer.Ordinal)
        Private ReadOnly _pictures As New List(Of (Id As String, Source As String))

        Private Function DrawPictureMarker(style As XElement, x As Double, y As Double, radius As Double) As Boolean
            Dim blip = style?.Element(Art + "blipFill")?.Element(Art + "blip")
            Dim relationship = CStr(blip?.Attribute(MarkerRelationship + "embed"))
            If String.IsNullOrEmpty(relationship) Then Return False
            Dim id As String = Nothing
            If Not _pictureIds.TryGetValue(relationship, id) Then
                Dim dataUrl = _chart.ReadPicture(relationship)
                If dataUrl IsNot Nothing Then
                    id = "chart-picture-" & (_pictures.Count + 1).ToString(CultureInfo.InvariantCulture)
                    _pictures.Add((id, dataUrl))
                End If
                _pictureIds.Add(relationship, id)
            End If
            If id Is Nothing Then Return False

            Start("use", "transform", $"translate({N(x - radius)} {N(y - radius)}) scale({N(radius * 2)})")
            _writer.WriteAttributeString("xlink", "href", XlinkNamespace, "#" & id)
            _writer.WriteEndElement()
            Return True
        End Function

        Private Sub DrawPictureDefinitions()
            If _pictures.Count = 0 Then Return
            Start("defs")
            For Each picture In _pictures
                Start("image", "id", picture.Id, "width", "1", "height", "1", "preserveAspectRatio", "xMidYMid meet")
                _writer.WriteAttributeString("xlink", "href", XlinkNamespace, picture.Source)
                _writer.WriteEndElement()
            Next
            _writer.WriteEndElement()
        End Sub
    End Class
End Namespace
