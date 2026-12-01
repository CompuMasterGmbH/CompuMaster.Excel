Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly Excel2003Html As XNamespace = "http://www.w3.org/TR/REC-html40"
        Private Shared ReadOnly NoteVml As XNamespace = "urn:schemas-microsoft-com:vml"
        Private Shared ReadOnly NoteOffice As XNamespace = "urn:schemas-microsoft-com:office:office"
        Private Shared ReadOnly NoteExcel As XNamespace = "urn:schemas-microsoft-com:office:excel"

        Private Shared Sub AppendExcel2003RichText(output As OpenXmlCompositeElement, value As XElement)
            If Not value.HasElements Then
                output.AppendChild(Excel2003Text(value.Value))
                Return
            End If
            AppendExcel2003TextRuns(output, value, New RunProperties(), 0)
        End Sub

        Private Shared Sub AppendExcel2003TextRuns(output As OpenXmlCompositeElement, parent As XElement, style As RunProperties, depth As Integer)
            If depth > 32 Then Throw New InvalidDataException("The Excel XML Spreadsheet rich text nesting limit was exceeded.")
            For Each node In parent.Nodes()
                Dim text = TryCast(node, XText)
                If text IsNot Nothing Then
                    AddExcel2003TextRun(output, style, text.Value)
                    Continue For
                End If
                Dim element = TryCast(node, XElement)
                If element Is Nothing Then Continue For
                Dim inherited = DirectCast(style.CloneNode(True), RunProperties)
                Select Case element.Name.LocalName.ToUpperInvariant()
                    Case "BR"
                        AddExcel2003TextRun(output, style, vbLf)
                        Continue For
                    Case "B" : SetExcel2003RunProperty(inherited, New Bold())
                    Case "I" : SetExcel2003RunProperty(inherited, New Italic())
                    Case "U" : SetExcel2003RunProperty(inherited, New Underline())
                    Case "S", "STRIKE" : SetExcel2003RunProperty(inherited, New Strike())
                    Case "SUB" : SetExcel2003RunProperty(inherited, New VerticalTextAlignment With {.Val = VerticalAlignmentRunValues.Subscript})
                    Case "SUP" : SetExcel2003RunProperty(inherited, New VerticalTextAlignment With {.Val = VerticalAlignmentRunValues.Superscript})
                    Case "FONT"
                        Dim face = CStr(element.Attribute(Excel2003Html + "Face"))
                        If face IsNot Nothing Then SetExcel2003RunProperty(inherited, New RunFont With {.Val = face})
                        Dim color = Excel2003Color(CStr(element.Attribute(Excel2003Html + "Color")))
                        If color IsNot Nothing Then SetExcel2003RunProperty(inherited, New Color With {.Rgb = color})
                        Dim size = ReadExcel2003Number(CStr(element.Attribute(Excel2003Html + "Size")))
                        If size.HasValue Then SetExcel2003RunProperty(inherited, New FontSize With {.Val = size.Value})
                End Select
                AppendExcel2003TextRuns(output, element, inherited, depth + 1)
            Next
        End Sub

        Private Shared Sub SetExcel2003RunProperty(Of T As OpenXmlElement)(style As RunProperties, value As T)
            style.RemoveAllChildren(Of T)()
            style.AddChild(value, True)
        End Sub

        Private Shared Sub AddExcel2003TextRun(output As OpenXmlCompositeElement, style As RunProperties, value As String)
            If value.Length = 0 Then Return
            Dim run As New Run()
            If style.HasChildren Then run.RunProperties = DirectCast(style.CloneNode(True), RunProperties)
            run.AppendChild(Excel2003Text(value))
            output.AppendChild(run)
        End Sub

        Private Shared Function Excel2003Text(value As String) As Text
            Return New Text(EncodeText(value)) With {.Space = SpaceProcessingModeValues.Preserve}
        End Function

        Private Shared Sub AppendExcel2003Notes(part As WorksheetPart, notes As List(Of KeyValuePair(Of String, XElement)))
            If notes.Count = 0 Then Return
            Dim authors As New Authors()
            Dim identifiers As New Dictionary(Of String, UInteger)(StringComparer.Ordinal)
            Dim comments As New CommentList()
            Dim drawing As New XElement("xml",
                New XAttribute(XNamespace.Xmlns + "v", NoteVml.NamespaceName),
                New XAttribute(XNamespace.Xmlns + "o", NoteOffice.NamespaceName),
                New XAttribute(XNamespace.Xmlns + "x", NoteExcel.NamespaceName),
                New XElement(NoteOffice + "shapelayout", New XAttribute(NoteVml + "ext", "edit"),
                    New XElement(NoteOffice + "idmap", New XAttribute(NoteVml + "ext", "edit"), New XAttribute("data", 1))),
                New XElement(NoteVml + "shapetype", New XAttribute("id", "_x0000_t202"), New XAttribute("coordsize", "21600,21600"),
                    New XAttribute(NoteOffice + "spt", 202), New XAttribute("path", "m,l,21600r21600,l21600,xe"),
                    New XElement(NoteVml + "stroke", New XAttribute("joinstyle", "miter")),
                    New XElement(NoteVml + "path", New XAttribute("gradientshapeok", "t"), New XAttribute(NoteOffice + "connecttype", "rect"))))
            Dim worksheet = part.Worksheet
            Dim dimensions = worksheet.GetFirstChild(Of SheetFormatProperties)()
            Dim rowHeight = If(dimensions?.DefaultRowHeight?.Value, 15.0)
            Dim columnWidth = If(dimensions?.DefaultColumnWidth?.Value, Excel2003ColumnWidth(60))
            Dim rowPositions(65536) As Double
            Dim columnPositions(256) As Double
            For index = 1 To rowPositions.Length - 1
                rowPositions(index) = rowHeight
            Next
            For Each row In worksheet.GetFirstChild(Of SheetData)().Elements(Of Row)()
                rowPositions(CInt(row.RowIndex.Value)) = If(If(row.Hidden?.Value, False), 0, If(row.Height?.Value, rowHeight))
            Next
            For index = 1 To columnPositions.Length - 1
                columnPositions(index) = ColumnWidthInPixels(columnWidth, 7) * 0.75
            Next
            Dim columns = worksheet.GetFirstChild(Of Columns)()
            If columns IsNot Nothing Then
                For Each column In columns.Elements(Of Column)()
                    For index = CInt(column.Min.Value) To CInt(column.Max.Value)
                        columnPositions(index) = If(If(column.Hidden?.Value, False), 0,
                            ColumnWidthInPixels(If(column.Width?.Value, columnWidth), 7) * 0.75)
                    Next
                Next
            End If
            For index = 1 To rowPositions.Length - 1
                rowPositions(index) += rowPositions(index - 1)
            Next
            For index = 1 To columnPositions.Length - 1
                columnPositions(index) += columnPositions(index - 1)
            Next

            For Each entry In notes
                Dim author = If(XmlStyleValue(entry.Value, "Author"), "")
                Dim id As UInteger
                If Not identifiers.TryGetValue(author, id) Then
                    id = CUInt(identifiers.Count)
                    identifiers.Add(author, id)
                    authors.AppendChild(New Author(author))
                End If
                Dim note As New Comment With {.Reference = entry.Key, .AuthorId = id}
                note.CommentText = New CommentText()
                Dim text = entry.Value.Element(Excel2003 + "Data")
                If text IsNot Nothing Then AppendExcel2003RichText(note.CommentText, text)
                comments.AppendChild(note)
                Dim address As New ExcelCell(Nothing, entry.Key, ExcelCell.ValueTypes.All)
                Dim visible = Excel2003AttributeFlag(entry.Value, "ShowAlways")
                Dim left = (columnPositions(address.ColumnIndex + 1) + 11.25).ToString(CultureInfo.InvariantCulture)
                Dim top = (rowPositions(address.RowIndex) + 1.5).ToString(CultureInfo.InvariantCulture)
                drawing.Add(New XElement(NoteVml + "shape",
                    New XAttribute("id", "_x0000_s" & (1024 + comments.ChildElements.Count).ToString(CultureInfo.InvariantCulture)),
                    New XAttribute("type", "#_x0000_t202"),
                    New XAttribute("style", $"position:absolute;margin-left:{left}pt;margin-top:{top}pt;width:96pt;height:64.5pt;visibility:" &
                        If(visible, "visible", "hidden")),
                    New XAttribute("fillcolor", "#ffffe1"),
                    New XElement(NoteVml + "textbox", New XElement("div")),
                    New XElement(NoteExcel + "ClientData", New XAttribute("ObjectType", "Note"),
                        New XElement(NoteExcel + "Row", address.RowIndex),
                        New XElement(NoteExcel + "Column", address.ColumnIndex),
                        If(visible, New XElement(NoteExcel + "Visible"), Nothing))))
            Next
            part.AddNewPart(Of WorksheetCommentsPart)().Comments = New Comments(authors, comments)
            Dim vml = part.AddNewPart(Of VmlDrawingPart)()
            Using output = vml.GetStream(FileMode.Create, FileAccess.Write),
                  writer = XmlWriter.Create(output, New XmlWriterSettings With {.Encoding = New UTF8Encoding(False)})
                drawing.Save(writer)
            End Using
            part.Worksheet.AppendChild(New LegacyDrawing With {.Id = part.GetIdOfPart(vml)})
        End Sub

    End Class

End Namespace
