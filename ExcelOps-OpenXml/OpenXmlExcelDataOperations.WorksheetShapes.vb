Imports System.Xml
Imports DocumentFormat.OpenXml.Packaging
Imports Art = DocumentFormat.OpenXml.Drawing
Imports Graphic = DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports Color = System.Drawing.Color

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Lists top-level shapes and text boxes on a worksheet.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Drawing properties, stored preset geometry tokens and plain text in drawing order.</returns>
        Public Function GetWorksheetShapes(sheetName As String) As IReadOnlyList(Of (Info As ExcelWorksheetObjectInfo, Geometry As String, IsTextBox As Boolean, Text As String))
            Using LockWorkbookOperation()
                Dim drawing = GetWorksheetPart(sheetName).DrawingsPart?.WorksheetDrawing
                Return Array.AsReadOnly(DrawingObjects(Of Graphic.Shape)(drawing).Select(
                    Function(shape)
                        Dim info = DrawingObjectInfo(shape.NonVisualShapeProperties?.NonVisualDrawingProperties)
                        Dim geometry = shape.ShapeProperties?.GetFirstChild(Of Art.PresetGeometry)()?.Preset?.InnerText
                        Dim textBox = If(shape.NonVisualShapeProperties?.NonVisualShapeDrawingProperties?.TextBox?.Value, False)
                        Dim text = If(shape.TextBody Is Nothing, Nothing,
                            String.Join(vbLf, shape.TextBody.Elements(Of Art.Paragraph)().
                                        Select(Function(paragraph) String.Concat(paragraph.Descendants(Of Art.Text)().Select(Function(item) item.Text)))))
                        Return (info, geometry, textBox, text)
                    End Function).Where(Function(item) item.info IsNot Nothing).ToArray())
            End Using
        End Function

        ''' <summary>Adds a basic DrawingML shape or text box to a worksheet.</summary>
        ''' <param name="range">Rectangle whose cell edges define the anchor.</param>
        ''' <param name="name">Name displayed for the drawing in Excel.</param>
        ''' <param name="kind">Geometry or text-box type.</param>
        ''' <param name="text">Optional plain text displayed inside the shape.</param>
        ''' <param name="fillColor">Optional solid background color.</param>
        ''' <param name="outlineColor">Optional solid outline color.</param>
        ''' <param name="description">Optional alternative text.</param>
        ''' <returns>New drawing identifier.</returns>
        Public Function AddWorksheetShape(range As ExcelRange, name As String, kind As ExcelWorksheetShapeKind,
                                          Optional text As String = Nothing, Optional fillColor As Color? = Nothing,
                                          Optional outlineColor As Color? = Nothing, Optional description As String = Nothing) As UInteger
            ValidateDrawingRange(range)
            If String.IsNullOrWhiteSpace(name) Then Throw New ArgumentException("Expected a drawing name.", NameOf(name))
            If Not [Enum].IsDefined(GetType(ExcelWorksheetShapeKind), kind) Then Throw New ArgumentOutOfRangeException(NameOf(kind))
            XmlConvert.VerifyXmlChars(name)
            If text IsNot Nothing Then XmlConvert.VerifyXmlChars(text)
            If description IsNot Nothing Then XmlConvert.VerifyXmlChars(description)
            Dim id As UInteger
            EditWorksheetPackage(range.SheetName,
                Sub(part)
                    Dim drawing = GetOrCreateWorksheetDrawing(part)
                    id = NextWorksheetDrawingId(drawing)
                    Dim presets = {Art.ShapeTypeValues.Rectangle, Art.ShapeTypeValues.RoundRectangle, Art.ShapeTypeValues.Ellipse, Art.ShapeTypeValues.Rectangle}
                    Dim properties As New Graphic.ShapeProperties(New Art.PresetGeometry(New Art.AdjustValueList()) With {.Preset = presets(CInt(kind))})
                    If fillColor.HasValue Then
                        SetChartSolidFill(properties, fillColor.Value)
                    Else
                        properties.AppendChild(New Art.NoFill())
                    End If
                    Dim outline As New Art.Outline()
                    If outlineColor.HasValue Then
                        SetChartSolidFill(outline, outlineColor.Value)
                    Else
                        outline.AppendChild(New Art.NoFill())
                    End If
                    properties.AppendChild(outline)
                    Dim common As New Graphic.NonVisualDrawingProperties With {.Id = id, .Name = name}
                    If description IsNot Nothing Then common.Description = description
                    Dim visual As New Graphic.NonVisualShapeDrawingProperties()
                    If kind = ExcelWorksheetShapeKind.TextBox Then visual.TextBox = True
                    Dim shape As New Graphic.Shape(New Graphic.NonVisualShapeProperties(common, visual), properties)
                    If text IsNot Nothing OrElse kind = ExcelWorksheetShapeKind.TextBox Then WriteWorksheetShapeText(shape, If(text, ""))
                    drawing.WorksheetDrawing.AppendChild(CreateWorksheetObjectAnchor(range, shape))
                    drawing.WorksheetDrawing.Save()
                End Sub)
            Return id
        End Function

        ''' <summary>Replaces the text in a top-level worksheet shape or text box.</summary>
        ''' <param name="sheetName">Worksheet containing the shape.</param>
        ''' <param name="id">Drawing identifier returned by <see cref="GetWorksheetShapes"/>.</param>
        ''' <param name="text">Plain text to store. An empty string clears the text.</param>
        ''' <remarks>Retains the geometry and text-box body settings. Rich-text runs are replaced by plain text.</remarks>
        Public Sub SetWorksheetShapeText(sheetName As String, id As UInteger, text As String)
            If text Is Nothing Then Throw New ArgumentNullException(NameOf(text))
            XmlConvert.VerifyXmlChars(text)
            EditWorksheetPackage(sheetName,
                Sub(part)
                    Dim shape = FindEditableWorksheetShape(part.DrawingsPart, id)
                    WriteWorksheetShapeText(shape, text)
                    part.DrawingsPart.WorksheetDrawing.Save()
                End Sub)
        End Sub

        ''' <summary>Moves and resizes a top-level worksheet shape or text box.</summary>
        ''' <param name="id">Drawing identifier returned by <see cref="GetWorksheetShapes"/>.</param>
        ''' <param name="range">New rectangle on the shape's current worksheet.</param>
        Public Sub MoveWorksheetShape(id As UInteger, range As ExcelRange)
            ValidateDrawingRange(range)
            EditWorksheetPackage(range.SheetName,
                Sub(part) ReplaceObjectAnchor(part.DrawingsPart, FindEditableWorksheetShape(part.DrawingsPart, id), range))
        End Sub

        ''' <summary>Removes a standalone worksheet shape or text box.</summary>
        ''' <param name="sheetName">Worksheet containing the shape.</param>
        ''' <param name="id">Drawing identifier returned by <see cref="GetWorksheetShapes"/>.</param>
        Public Sub RemoveWorksheetShape(sheetName As String, id As UInteger)
            EditWorksheetPackage(sheetName,
                Sub(part)
                    Dim shape = FindEditableWorksheetShape(part.DrawingsPart, id)
                    If shape.Descendants().Any(Function(element) element.GetAttributes().
                        Any(Function(attribute) attribute.NamespaceUri = "http://schemas.openxmlformats.org/officeDocument/2006/relationships")) Then
                        Throw UnsupportedOperation("Removing a worksheet shape with its own drawing relationships")
                    End If
                    shape.Parent.Remove()
                    part.DrawingsPart.WorksheetDrawing.Save()
                End Sub)
        End Sub

        Private Function FindEditableWorksheetShape(drawing As DrawingsPart, id As UInteger) As Graphic.Shape
            Dim shape = DrawingObjects(Of Graphic.Shape)(drawing?.WorksheetDrawing).SingleOrDefault(
                Function(item) If(item.NonVisualShapeProperties?.NonVisualDrawingProperties?.Id?.Value, 0UI) = id)
            If shape Is Nothing Then Throw New ArgumentException("The worksheet has no top-level shape with that identifier.", NameOf(id))
            If Not String.IsNullOrEmpty(shape.Macro?.Value) OrElse Not String.IsNullOrEmpty(shape.TextLink?.Value) Then
                Throw UnsupportedOperation("Editing a worksheet shape with a macro or linked text")
            End If
            Return shape
        End Function

        Private Shared Sub WriteWorksheetShapeText(shape As Graphic.Shape, text As String)
            Dim body = shape.TextBody
            If body Is Nothing Then
                body = New Graphic.TextBody(New Art.BodyProperties(), New Art.ListStyle())
                shape.TextBody = body
            End If
            body.RemoveAllChildren(Of Art.Paragraph)()
            For Each line In text.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Split(ChrW(10))
                body.AppendChild(New Art.Paragraph(New Art.Run(New Art.Text(line))))
            Next
        End Sub

    End Class

End Namespace
