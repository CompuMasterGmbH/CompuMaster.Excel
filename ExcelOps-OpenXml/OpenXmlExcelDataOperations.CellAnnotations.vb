Imports System.Globalization
Imports System.IO
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the hyperlink attached to an individual worksheet cell.</summary>
        ''' <param name="cell">Cell to inspect.</param>
        ''' <returns>A detached hyperlink, or null when no hyperlink is attached.</returns>
        Public Function GetCellHyperlink(cell As ExcelCell) As ExcelCellHyperlink
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(cell.SheetName)
                Dim link = FindCellHyperlink(part, cell)
                If link Is Nothing Then Return Nothing
                Return New ExcelCellHyperlink With {
                    .Target = part.HyperlinkRelationships.FirstOrDefault(Function(relation) relation.Id = link.Id?.Value)?.Uri,
                    .Location = link.Location?.Value, .DisplayText = link.Display?.Value, .ScreenTip = link.Tooltip?.Value
                }
            End Using
        End Function

        ''' <summary>Sets or removes a hyperlink attached to a single worksheet cell.</summary>
        ''' <param name="cell">Cell to edit.</param>
        ''' <param name="link">External URI or workbook location, or null to remove the hyperlink.</param>
        ''' <remarks>Retains the current cell value and formatting. The engine does not navigate to the link.</remarks>
        Public Sub SetCellHyperlink(cell As ExcelCell, link As ExcelCellHyperlink)
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            If link IsNot Nothing Then
                If link.Target Is Nothing AndAlso String.IsNullOrWhiteSpace(link.Location) Then
                    Throw New ArgumentException("Expected a hyperlink URI or workbook location.", NameOf(link))
                End If
                If link.Target IsNot Nothing AndAlso (Not link.Target.IsAbsoluteUri OrElse
                    Not {"https", "http", "mailto", "file", "ftp"}.Contains(link.Target.Scheme, StringComparer.OrdinalIgnoreCase)) Then
                    Throw New ArgumentException("Expected an absolute HTTP, HTTPS, mail, file or FTP URI.", NameOf(link))
                End If
                If link.Location IsNot Nothing Then XmlConvert.VerifyXmlChars(link.Location)
                If link.DisplayText IsNot Nothing Then XmlConvert.VerifyXmlChars(link.DisplayText)
                If link.ScreenTip IsNot Nothing Then XmlConvert.VerifyXmlChars(link.ScreenTip)
            End If
            EditWorksheetPackage(cell.SheetName,
                Sub(part)
                    Dim existing = FindCellHyperlink(part, cell)
                    Dim address = ExcelCell.LocalCellAddress(cell.RowIndex, cell.ColumnIndex)
                    If existing IsNot Nothing AndAlso Not String.Equals(existing.Reference.Value, address, StringComparison.OrdinalIgnoreCase) Then
                        Throw UnsupportedOperation("Editing one cell within a multi-cell hyperlink")
                    End If
                    Dim links = part.Worksheet.GetFirstChild(Of Hyperlinks)()
                    If link Is Nothing AndAlso existing Is Nothing Then Return
                    Dim oldId = existing?.Id?.Value
                    existing?.Remove()
                    If link IsNot Nothing Then
                        If links Is Nothing Then
                            links = New Hyperlinks()
                            part.Worksheet.AddChild(links)
                        End If
                        Dim replacement As New Hyperlink With {
                            .Reference = address, .Location = link.Location, .Display = link.DisplayText, .Tooltip = link.ScreenTip
                        }
                        If link.Target IsNot Nothing Then replacement.Id = part.AddHyperlinkRelationship(link.Target, True).Id
                        links.AppendChild(replacement)
                    End If
                    If oldId IsNot Nothing AndAlso Not links.Elements(Of Hyperlink)().Any(Function(item) item.Id?.Value = oldId) Then
                        Dim relation = part.HyperlinkRelationships.FirstOrDefault(Function(item) item.Id = oldId)
                        If relation IsNot Nothing Then part.DeleteReferenceRelationship(relation)
                    End If
                    If Not links.HasChildren Then links.Remove()
                End Sub)
        End Sub

        Private Shared Function FindCellHyperlink(part As WorksheetPart, cell As ExcelCell) As Hyperlink
            Return part.Worksheet.GetFirstChild(Of Hyperlinks)()?.Elements(Of Hyperlink)().FirstOrDefault(
                Function(item)
                    Dim range As New ExcelRange(cell.SheetName, item.Reference.Value)
                    Return CellIsInRange(cell.RowIndex, cell.ColumnIndex, range)
                End Function)
        End Function

        ''' <summary>Reads the saved text and author of a worksheet note.</summary>
        ''' <param name="cell">Cell to inspect.</param>
        ''' <returns>A detached note, or null if no legacy note is attached.</returns>
        Public Function GetCellNote(cell As ExcelCell) As ExcelCellNote
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(cell.SheetName)
                Dim comments = part.WorksheetCommentsPart?.Comments
                Dim address = ExcelCell.LocalCellAddress(cell.RowIndex, cell.ColumnIndex)
                Dim note = FindCellNote(comments, address)
                If note Is Nothing OrElse IsThreadedPlaceholder(comments, note) Then Return Nothing
                Dim author = comments.Authors?.Elements(Of Author)().ElementAtOrDefault(CInt(If(note.AuthorId?.Value, 0UI)))
                Return New ExcelCellNote(DecodeText(If(note.CommentText?.InnerText, "")), If(author?.Text, ""))
            End Using
        End Function

        ''' <summary>Sets or removes a legacy Excel worksheet note.</summary>
        ''' <param name="cell">Cell whose note is edited.</param>
        ''' <param name="note">New plain text and author, or null to remove the note.</param>
        ''' <remarks>Retains unrelated notes and drawings. Threaded comments use a different file format.</remarks>
        Public Sub SetCellNote(cell As ExcelCell, note As ExcelCellNote)
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            If note IsNot Nothing Then
                If note.Text Is Nothing OrElse note.Text.Length > 32767 Then Throw New ArgumentException("Expected a note of at most 32767 characters.", NameOf(note))
                If note.Author Is Nothing OrElse note.Author.Length > 255 Then Throw New ArgumentException("Expected a note author of at most 255 characters.", NameOf(note))
                XmlConvert.VerifyXmlChars(note.Author)
            End If
            EditWorksheetPackage(cell.SheetName,
                Sub(part)
                    If ThreadedCellEntries(part, cell).Length > 0 Then Throw UnsupportedOperation("Editing a worksheet note on a threaded comment cell")
                    UpdateCellNote(part, cell, note)
                End Sub)
        End Sub

        Private Sub UpdateCellNote(part As WorksheetPart, cell As ExcelCell, note As ExcelCellNote)
            Dim address = ExcelCell.LocalCellAddress(cell.RowIndex, cell.ColumnIndex)
            Dim commentsPart = part.WorksheetCommentsPart
            Dim comments = commentsPart?.Comments
            Dim previous = FindCellNote(comments, address)
            If previous Is Nothing AndAlso note Is Nothing Then Return
            If comments Is Nothing Then
                commentsPart = part.AddNewPart(Of WorksheetCommentsPart)()
                comments = New Comments(New Authors(), New CommentList())
                commentsPart.Comments = comments
            End If
            If note Is Nothing Then
                previous.Remove()
                If comments.CommentList.HasChildren Then
                    comments.Save()
                Else
                    part.DeletePart(commentsPart)
                End If
                UpdateNoteDrawing(part, cell, removing:=True)
                Return
            End If

            Dim authors = comments.Authors.Elements(Of Author)().ToArray()
            Dim index = Array.FindIndex(authors, Function(author) String.Equals(author.Text, note.Author, StringComparison.Ordinal))
            If index < 0 Then
                index = authors.Length
                comments.Authors.AppendChild(New Author(note.Author))
            End If
            Dim item = If(previous, New Comment With {.Reference = address})
            item.AuthorId = CUInt(index)
            item.CommentText = New CommentText(Excel2003Text(note.Text))
            If previous Is Nothing Then comments.CommentList.AppendChild(item)
            comments.Save()
            If previous Is Nothing Then UpdateNoteDrawing(part, cell, removing:=False)
        End Sub

        Private Shared Function FindCellNote(comments As Comments, address As String) As Comment
            Return comments?.CommentList?.Elements(Of Comment)().FirstOrDefault(
                Function(note) String.Equals(note.Reference?.Value, address, StringComparison.OrdinalIgnoreCase))
        End Function

        Private Sub UpdateNoteDrawing(part As WorksheetPart, cell As ExcelCell, removing As Boolean)
            Dim legacy = part.Worksheet.GetFirstChild(Of LegacyDrawing)()
            Dim drawing As VmlDrawingPart
            Dim xml As XElement
            If legacy IsNot Nothing Then
                drawing = TryCast(part.GetPartById(legacy.Id.Value), VmlDrawingPart)
                If drawing Is Nothing Then Throw UnsupportedOperation("Editing notes without a valid VML drawing")
                Using input = drawing.GetStream(FileMode.Open, FileAccess.Read),
                      reader = XmlReader.Create(input, PackageXmlReaderSettings())
                    xml = XElement.Load(reader, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                End Using
            Else
                If removing Then Return
                drawing = part.AddNewPart(Of VmlDrawingPart)()
                part.Worksheet.AddChild(New LegacyDrawing With {.Id = part.GetIdOfPart(drawing)})
                xml = New XElement("xml", New XAttribute(XNamespace.Xmlns + "v", NoteVml.NamespaceName),
                    New XAttribute(XNamespace.Xmlns + "o", NoteOffice.NamespaceName), New XAttribute(XNamespace.Xmlns + "x", NoteExcel.NamespaceName))
            End If

            Dim existing = xml.Elements(NoteVml + "shape").FirstOrDefault(
                Function(shape)
                    Dim data = shape.Element(NoteExcel + "ClientData")
                    Return CStr(data?.Attribute("ObjectType")) = "Note" AndAlso
                        CStr(data?.Element(NoteExcel + "Row")) = cell.RowIndex.ToString(CultureInfo.InvariantCulture) AndAlso
                        CStr(data?.Element(NoteExcel + "Column")) = cell.ColumnIndex.ToString(CultureInfo.InvariantCulture)
                End Function)
            If removing Then
                existing?.Remove()
            ElseIf existing Is Nothing Then
                If Not xml.Elements(NoteVml + "shapetype").Any(Function(item) CStr(item.Attribute("id")) = "_x0000_t202") Then
                    xml.AddFirst(New XElement(NoteVml + "shapetype",
                        New XAttribute("id", "_x0000_t202"), New XAttribute("coordsize", "21600,21600"),
                        New XAttribute(NoteOffice + "spt", 202), New XAttribute("path", "m,l,21600r21600,l21600,xe"),
                        New XElement(NoteVml + "stroke", New XAttribute("joinstyle", "miter")),
                        New XElement(NoteVml + "path", New XAttribute("gradientshapeok", "t"), New XAttribute(NoteOffice + "connecttype", "rect"))))
                End If
                Dim ids = New HashSet(Of String)(xml.Descendants(NoteVml + "shape").
                    Select(Function(item) CStr(item.Attribute("id"))), StringComparer.Ordinal)
                Dim serial = 1025
                Dim id = "_x0000_s" & serial.ToString(CultureInfo.InvariantCulture)
                While ids.Contains(id)
                    serial += 1
                    id = "_x0000_s" & serial.ToString(CultureInfo.InvariantCulture)
                End While
                Dim anchor = String.Format(CultureInfo.InvariantCulture, "{0}, 15, {1}, 2, {2}, 10, {3}, 15",
                    System.Math.Min(cell.ColumnIndex + 1, ColumnCount - 1), cell.RowIndex,
                    System.Math.Min(cell.ColumnIndex + 3, ColumnCount - 1), System.Math.Min(cell.RowIndex + 3, RowCount - 1))
                xml.Add(New XElement(NoteVml + "shape", New XAttribute("id", id), New XAttribute("type", "#_x0000_t202"),
                    New XAttribute("style", "position:absolute;width:96pt;height:64.5pt;visibility:hidden"),
                    New XAttribute("fillcolor", "#ffffe1"), New XElement(NoteVml + "textbox", New XElement("div")),
                    New XElement(NoteExcel + "ClientData", New XAttribute("ObjectType", "Note"),
                        New XElement(NoteExcel + "MoveWithCells"), New XElement(NoteExcel + "SizeWithCells"), New XElement(NoteExcel + "Anchor", anchor),
                        New XElement(NoteExcel + "Row", cell.RowIndex), New XElement(NoteExcel + "Column", cell.ColumnIndex))))
            End If
            Using output = drawing.GetStream(FileMode.Create, FileAccess.Write),
                  writer = XmlWriter.Create(output, New XmlWriterSettings With {.Encoding = New System.Text.UTF8Encoding(False)})
                xml.Save(writer)
            End Using
        End Sub

    End Class

End Namespace
