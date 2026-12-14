Imports System.Globalization
Imports System.IO
Imports System.Text.RegularExpressions
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports SkiaSharp

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        Private NotInheritable Partial Class PdfWorksheet

            Private Shared ReadOnly HeaderVml As XNamespace = "urn:schemas-microsoft-com:vml"
            Private Shared ReadOnly HeaderOffice As XNamespace = "urn:schemas-microsoft-com:office:office"
            Private Shared ReadOnly VmlLength As New Regex(
                "\A(?<value>[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+))(?<unit>pt|in|cm|mm|pc|px)?\z", RegexOptions.CultureInvariant)
            Private ReadOnly _headerPictures As New Dictionary(Of String, PdfHeaderPicture)(StringComparer.OrdinalIgnoreCase)
            Private _headerDrawing As VmlDrawingPart
            Private _headerShapes As XElement()

            Private Function GetHeaderPicture(id As String) As PdfHeaderPicture
                Dim picture As PdfHeaderPicture = Nothing
                If Not _headerPictures.TryGetValue(id, picture) Then
                    picture = ReadHeaderPicture(id)
                    _headerPictures.Add(id, picture)
                End If
                Return picture
            End Function

            Private Function ReadHeaderPicture(id As String) As PdfHeaderPicture
                If _headerShapes Is Nothing Then
                    _headerShapes = Array.Empty(Of XElement)()
                    Dim reference = _part.Worksheet.GetFirstChild(Of LegacyDrawingHeaderFooter)()
                    _headerDrawing = GetVmlPart(_part, reference?.Id?.Value)
                    If _headerDrawing IsNot Nothing Then
                        Try
                            Using input = _headerDrawing.GetStream(FileMode.Open, FileAccess.Read),
                                  reader = XmlReader.Create(input, _owner.PackageXmlReaderSettings())
                                _headerShapes = XDocument.Load(reader).Descendants(HeaderVml + "shape").ToArray()
                            End Using
                        Catch ex As XmlException
                            _settings.Unsupported($"Sheet '{_name}' has an invalid VML header or footer drawing.")
                            Return Nothing
                        End Try
                    End If
                End If
                Dim shape = _headerShapes.FirstOrDefault(Function(candidate) String.Equals(CStr(candidate.Attribute("id")), id, StringComparison.OrdinalIgnoreCase))
                Dim imageData = shape?.Element(HeaderVml + "imagedata")
                Dim relationship = CStr(imageData?.Attribute(HeaderOffice + "relid"))
                Dim relatedPart As OpenXmlPart = Nothing
                If String.IsNullOrEmpty(relationship) OrElse Not _headerDrawing.TryGetPartById(relationship, relatedPart) OrElse
                   Not TypeOf relatedPart Is ImagePart Then
                    _settings.Unsupported($"Sheet '{_name}' has no embedded header or footer picture for &G in section '{id}'.")
                    Return Nothing
                End If

                Dim dimensions As New Dictionary(Of String, Double)(StringComparer.OrdinalIgnoreCase)
                For Each declaration In If(CStr(shape.Attribute("style")), String.Empty).Split(";"c)
                    Dim separator = declaration.IndexOf(":"c)
                    If separator < 0 Then Continue For
                    Dim name = declaration.Substring(0, separator).Trim()
                    Dim points As Double
                    If TryVmlPoints(declaration.Substring(separator + 1).Trim(), points) Then dimensions(name) = points
                Next
                Dim width, height, left, top As Double
                If Not dimensions.TryGetValue("width", width) OrElse Not dimensions.TryGetValue("height", height) OrElse
                   width <= 0 OrElse height <= 0 Then
                    _settings.Unsupported($"Header or footer picture '{id}' on sheet '{_name}' has no supported VML dimensions.")
                    Return Nothing
                End If
                dimensions.TryGetValue("margin-left", left)
                dimensions.TryGetValue("margin-top", top)
                If imageData.Attributes().Any(Function(attribute) attribute.Name.LocalName.StartsWith("crop", StringComparison.Ordinal) AndAlso
                    attribute.Value <> "0" AndAlso attribute.Value <> "0f") Then
                    _settings.Unsupported($"Header or footer picture '{id}' on sheet '{_name}' uses VML cropping.")
                End If
                Dim image = ReadPdfImage(DirectCast(relatedPart, ImagePart), id)
                If image Is Nothing Then Return Nothing
                Return New PdfHeaderPicture(image, width, height, left, top)
            End Function

            Private Shared Function TryVmlPoints(length As String, ByRef points As Double) As Boolean
                Dim match = VmlLength.Match(length)
                If Not match.Success OrElse Not Double.TryParse(match.Groups("value").Value, NumberStyles.Float, CultureInfo.InvariantCulture, points) Then Return False
                Select Case match.Groups("unit").Value
                    Case "in" : points *= 72.0
                    Case "cm" : points *= 72.0 / 2.54
                    Case "mm" : points *= 72.0 / 25.4
                    Case "pc" : points *= 12.0
                    Case "px" : points *= 0.75
                End Select
                Return Math.Abs(points) <= 100000.0
            End Function

            Private NotInheritable Class PdfHeaderPicture
                Friend ReadOnly Image As SKImage
                Friend ReadOnly Width As Double
                Friend ReadOnly Height As Double
                Friend ReadOnly Left As Double
                Friend ReadOnly Top As Double

                Friend Sub New(image As SKImage, width As Double, height As Double, left As Double, top As Double)
                    Me.Image = image
                    Me.Width = width
                    Me.Height = height
                    Me.Left = left
                    Me.Top = top
                End Sub
            End Class

        End Class
    End Class
End Namespace
