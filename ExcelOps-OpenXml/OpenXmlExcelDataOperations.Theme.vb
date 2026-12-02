Imports System.Collections.ObjectModel
Imports System.Drawing
Imports System.Globalization
Imports System.Xml
Imports System.Xml.Linq
Imports Drawing = DocumentFormat.OpenXml.Drawing


Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly ThemeSlotNames As String() =
            {"lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"}

        Private _editedTheme As Drawing.Theme

        Private ReadOnly Property CurrentTheme As Drawing.Theme
            Get
                Return If(_editedTheme, WorkbookPart.ThemePart?.Theme)
            End Get
        End Property

        ''' <summary>Reads the workbook design palette.</summary>
        ''' <returns>A detached, read-only snapshot of the twelve effective RGB colors.</returns>
        ''' <remarks>Uses the default Office palette when the workbook has no embedded theme.</remarks>
        Public Function GetThemeColors() As IReadOnlyDictionary(Of ExcelThemeColorSlot, Color)
            Using LockWorkbookOperation()
                Dim palette = GetThemePalette()
                Dim colors As New Dictionary(Of ExcelThemeColorSlot, Color)
                For index = 0 To palette.Length - 1
                    Dim rgb = Integer.Parse(palette(index).Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture)
                    colors.Add(CType(index, ExcelThemeColorSlot), Color.FromArgb(&HFF000000 Or rgb))
                Next
                Return New ReadOnlyDictionary(Of ExcelThemeColorSlot, Color)(colors)
            End Using
        End Function

        ''' <summary>Changes selected slots in the workbook design palette.</summary>
        ''' <param name="colors">The opaque RGB colors to assign. Omitted slots retain their current colors.</param>
        ''' <remarks>Theme references and their tint values remain in the workbook. The active palette is used for subsequent exports and saves.</remarks>
        ''' <exception cref="ArgumentException">A supplied slot or color is invalid.</exception>
        ''' <exception cref="ArgumentNullException"><paramref name="colors"/> is null.</exception>
        Public Sub SetThemeColors(colors As IReadOnlyDictionary(Of ExcelThemeColorSlot, Color))
            If colors Is Nothing Then Throw New ArgumentNullException(NameOf(colors))
            Dim changes = colors.ToArray()
            For Each item In changes
                If Not [Enum].IsDefined(GetType(ExcelThemeColorSlot), item.Key) OrElse item.Value.IsEmpty OrElse item.Value.A <> 255 Then
                    Throw New ArgumentException("Expected a design slot and an opaque RGB color.", NameOf(colors))
                End If
            Next
            If changes.Length = 0 Then Return
            Using LockWorkbookOperation()
                Dim theme = If(DirectCast(CurrentTheme?.CloneNode(True), Drawing.Theme), CreateDefaultWorkbookTheme())
                Dim scheme = theme.ThemeElements?.ColorScheme
                If scheme Is Nothing Then Throw New NotSupportedException("The workbook theme has no color scheme.")
                For Each item In changes
                    Dim slot = scheme.ChildElements.SingleOrDefault(Function(child) child.LocalName = ThemeSlotNames(CInt(item.Key)))
                    If slot Is Nothing Then Throw New NotSupportedException("The workbook theme is missing color slot " & item.Key.ToString() & ".")
                    slot.RemoveAllChildren()
                    slot.AppendChild(New Drawing.RgbColorModelHex With {.Val = ToSpreadsheetRgb(item.Value).Substring(2)})
                Next
                _editedTheme = theme
            End Using
        End Sub

        ''' <summary>Copies the complete workbook design from another open workbook.</summary>
        ''' <param name="source">Open workbook supplying the design palette, fonts and effects.</param>
        ''' <exception cref="NotSupportedException">The source design refers to separate file parts.</exception>
        Public Sub CopyWorkbookThemeFrom(source As OpenXmlExcelDataOperations)
            If source Is Nothing Then Throw New ArgumentNullException(NameOf(source))
            If source Is Me Then Return
            Dim snapshot As Drawing.Theme
            Using source.LockWorkbookOperation()
                Dim part = source.WorkbookPart.ThemePart
                If part IsNot Nothing AndAlso (part.Parts.Any() OrElse part.ExternalRelationships.Any()) Then
                    Throw New NotSupportedException("Copying workbook themes that refer to separate parts is not supported.")
                End If
                snapshot = If(DirectCast(source.CurrentTheme?.CloneNode(True), Drawing.Theme), CreateDefaultWorkbookTheme())
            End Using
            Using LockWorkbookOperation()
                If IsClosed Then Throw New InvalidOperationException("No workbook is open.")
                _editedTheme = snapshot
            End Using
        End Sub

        Private Shared Function CreateDefaultWorkbookTheme() As Drawing.Theme
            Dim art As XNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main"
            Dim colors = ReadThemeColorPalette(Nothing)
            Dim slotOrder = {1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11}
            Dim palette As New XElement(art + "clrScheme", New XAttribute("name", "Office"))
            For Each index In slotOrder
                palette.Add(New XElement(art + ThemeSlotNames(index),
                    New XElement(art + "srgbClr", New XAttribute("val", colors(index).Substring(1)))))
            Next
            Dim fonts As New XElement(art + "fontScheme", New XAttribute("name", "Office"),
                DefaultThemeFont(art, "majorFont", "Cambria"), DefaultThemeFont(art, "minorFont", "Calibri"))
            Dim fills As New XElement(art + "fillStyleLst")
            Dim lines As New XElement(art + "lnStyleLst")
            Dim effects As New XElement(art + "effectStyleLst")
            Dim backgrounds As New XElement(art + "bgFillStyleLst")
            For Each width In {9525, 25400, 38100}
                fills.Add(DefaultThemeFill(art))
                lines.Add(New XElement(art + "ln", New XAttribute("w", width), DefaultThemeFill(art)))
                effects.Add(New XElement(art + "effectStyle", New XElement(art + "effectLst")))
                backgrounds.Add(DefaultThemeFill(art))
            Next
            Dim format As New XElement(art + "fmtScheme", New XAttribute("name", "Office"), fills, lines, effects, backgrounds)
            Dim root As New XElement(art + "theme", New XAttribute(XNamespace.Xmlns + "a", art.NamespaceName),
                                      New XAttribute("name", "Office"), New XElement(art + "themeElements", palette, fonts, format))
            Return New Drawing.Theme(root.ToString(SaveOptions.DisableFormatting))
        End Function

        Private Shared Function DefaultThemeFont(art As XNamespace, slot As String, font As String) As XElement
            Return New XElement(art + slot, New XElement(art + "latin", New XAttribute("typeface", font)),
                New XElement(art + "ea", New XAttribute("typeface", "")), New XElement(art + "cs", New XAttribute("typeface", "")))
        End Function

        Private Shared Function DefaultThemeFill(art As XNamespace) As XElement
            Return New XElement(art + "solidFill", New XElement(art + "schemeClr", New XAttribute("val", "phClr")))
        End Function

    End Class

End Namespace
