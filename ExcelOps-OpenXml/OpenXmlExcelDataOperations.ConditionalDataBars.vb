Imports DocumentFormat.OpenXml.Spreadsheet
Imports X14 = DocumentFormat.OpenXml.Office2010.Excel
Imports OfficeExcel = DocumentFormat.OpenXml.Office.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const ExtendedConditionalFormattingUri As String = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
        Private Const LinkedDataBarUri As String = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"

        ''' <summary>Reads modern display settings linked to a classic conditional formatting data bar.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="priority">Stored priority of the data bar.</param>
        ''' <returns>Detached settings, or null when the classic data bar has no modern settings.</returns>
        Public Function GetConditionalDataBarAppearance(sheetName As String, priority As Integer) As ExcelConditionalDataBarAppearance
            Using LockWorkbookOperation()
                Dim sheet = GetWorksheetPart(sheetName).Worksheet
                Dim classic = FindConditionalDataBar(sheet, priority)
                Dim extended = FindConditionalDataBarExtension(sheet, classic)
                Dim bar = extended?.GetFirstChild(Of X14.DataBar)()
                If bar Is Nothing Then Return Nothing
                Return New ExcelConditionalDataBarAppearance With {
                    .Gradient = If(bar.Gradient?.Value, True),
                    .Axis = If(ParseStyleEnum(Of ExcelDataBarAxis)(bar.AxisPosition?.InnerText), ExcelDataBarAxis.Automatic)
                }
            End Using
        End Function

        ''' <summary>Sets gradient and axis placement for a conditional formatting data bar.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="priority">Stored priority of an existing classic data bar.</param>
        ''' <param name="appearance">Modern display settings for Excel 2010 or later.</param>
        ''' <remarks>Retains the classic thresholds, colors and priority. The classic bar remains available to other renderers.</remarks>
        Public Sub SetConditionalDataBarAppearance(sheetName As String, priority As Integer, appearance As ExcelConditionalDataBarAppearance)
            If appearance Is Nothing Then Throw New ArgumentNullException(NameOf(appearance))
            If Not [Enum].IsDefined(GetType(ExcelDataBarAxis), appearance.Axis) Then Throw New ArgumentOutOfRangeException(NameOf(appearance))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim sheet = part.Worksheet
                If If(sheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Changing data bars in a protected worksheet")
                Dim classic = FindConditionalDataBar(sheet, priority)
                Dim linked = FindConditionalDataBarExtension(sheet, classic)
                Dim existing = linked?.GetFirstChild(Of X14.DataBar)()
                Dim current = DirectCast(existing?.CloneNode(True), X14.DataBar)
                If current Is Nothing Then current = CreateLinkedDataBar(classic.GetFirstChild(Of DataBar)())

                current.Gradient = appearance.Gradient
                current.AxisPosition = New X14.DataBarAxisPositionValues(ExcelStyleToken(appearance.Axis.ToString()))
                If appearance.Axis = ExcelDataBarAxis.None Then
                    current.RemoveAllChildren(Of X14.BarAxisColor)()
                ElseIf current.GetFirstChild(Of X14.BarAxisColor)() Is Nothing Then
                    current.AddChild(New X14.BarAxisColor With {.Rgb = New DocumentFormat.OpenXml.HexBinaryValue("FF000000")})
                End If

                If existing IsNot Nothing Then
                    linked.ReplaceChild(current, existing)
                Else
                    Dim container = sheet.Descendants(Of X14.ConditionalFormattings)().SingleOrDefault()
                    Dim classicExtension = classic.GetFirstChild(Of ConditionalFormattingRuleExtensionList)()
                    If classicExtension Is Nothing Then classicExtension = classic.AppendChild(New ConditionalFormattingRuleExtensionList())
                    Dim id = Guid.NewGuid().ToString("B").ToUpperInvariant()
                    Dim link As New ConditionalFormattingRuleExtension(New X14.Id(id)) With {.Uri = LinkedDataBarUri}
                    classicExtension.AppendChild(link)
                    If container Is Nothing Then
                        Dim extensions = sheet.GetFirstChild(Of WorksheetExtensionList)()
                        If extensions Is Nothing Then extensions = sheet.AppendChild(New WorksheetExtensionList())
                        container = New X14.ConditionalFormattings()
                        extensions.AppendChild(New WorksheetExtension(container) With {.Uri = ExtendedConditionalFormattingUri})
                    End If
                    Dim appliesTo = DirectCast(classic.Parent, ConditionalFormatting).SequenceOfReferences.InnerText
                    Dim rule As New X14.ConditionalFormattingRule(current) With {.Type = ConditionalFormatValues.DataBar, .Id = id}
                    container.AppendChild(New X14.ConditionalFormatting(rule, New OfficeExcel.ReferenceSequence(appliesTo)))
                End If
                _changedSheets.Add(part)
            End Using
        End Sub

        Private Function FindConditionalDataBar(sheet As Worksheet, priority As Integer) As ConditionalFormattingRule
            If priority < 1 Then Throw New ArgumentOutOfRangeException(NameOf(priority))
            Dim rule = sheet.Descendants(Of ConditionalFormattingRule)().SingleOrDefault(Function(item) If(item.Priority?.Value, 0) = priority)
            If rule?.GetFirstChild(Of DataBar)() Is Nothing Then Throw New ArgumentException("Expected an existing classic data bar.", NameOf(priority))
            If String.IsNullOrEmpty(DirectCast(rule.Parent, ConditionalFormatting).SequenceOfReferences?.InnerText) Then
                Throw UnsupportedOperation("Reading a data bar without a cell range")
            End If
            Return rule
        End Function

        Private Function FindConditionalDataBarExtension(sheet As Worksheet, classic As ConditionalFormattingRule) As X14.ConditionalFormattingRule
            Dim link = classic.GetFirstChild(Of ConditionalFormattingRuleExtensionList)()?.Elements(Of ConditionalFormattingRuleExtension)().
                SingleOrDefault(Function(item) String.Equals(item.Uri?.Value, LinkedDataBarUri, StringComparison.OrdinalIgnoreCase))
            If link Is Nothing Then Return Nothing
            Dim id = link.GetFirstChild(Of X14.Id)()?.Text
            Dim extended = If(String.IsNullOrEmpty(id), Nothing, sheet.Descendants(Of X14.ConditionalFormattingRule)().
                SingleOrDefault(Function(rule) String.Equals(rule.Id?.Value, id, StringComparison.OrdinalIgnoreCase)))
            If extended?.GetFirstChild(Of X14.DataBar)() Is Nothing Then Throw UnsupportedOperation("Reading a data bar with a broken extension link")
            Return extended
        End Function

        Private Shared Function CreateLinkedDataBar(classic As DataBar) As X14.DataBar
            Dim bar As New X14.DataBar With {
                .MinLength = If(classic.MinLength?.Value, 10UI), .MaxLength = If(classic.MaxLength?.Value, 90UI),
                .ShowValue = If(classic.ShowValue?.Value, True), .NegativeBarColorSameAsPositive = True
            }
            For Each condition In classic.Elements(Of ConditionalFormatValueObject)()
                Dim stored As New X14.ConditionalFormattingValueObject With {
                    .Type = New X14.ConditionalFormattingValueObjectTypeValues(condition.Type.InnerText)
                }
                If Not String.IsNullOrEmpty(condition.Val?.Value) Then stored.Formula = New OfficeExcel.Formula(condition.Val.Value)
                bar.AppendChild(stored)
            Next
            Return bar
        End Function

    End Class

End Namespace
