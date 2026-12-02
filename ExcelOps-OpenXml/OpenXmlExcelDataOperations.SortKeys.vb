Imports System.Globalization
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Class ResolvedSortField
            Friend ReadOnly Key As ExcelSortKey
            Friend ReadOnly Offset As Integer
            Friend ReadOnly CustomRanks As Dictionary(Of String, Integer)

            Friend Sub New(key As ExcelSortKey, offset As Integer, ranks As Dictionary(Of String, Integer))
                Me.Key = key
                Me.Offset = offset
                Me.CustomRanks = ranks
            End Sub
        End Class

        Private Function ResolveSortFields(keys As IReadOnlyList(Of ExcelSortKey), width As Integer, columns As String(),
                                           culture As CultureInfo, matchCase As Boolean, valuesOnly As Boolean) As ResolvedSortField()
            If keys.Count = 0 OrElse (Not valuesOnly AndAlso keys.Count > 64) Then
                Throw New ArgumentException("Expected sort fields within Excel's supported limit.", NameOf(keys))
            End If
            Dim fields As New List(Of ResolvedSortField)(keys.Count)
            Dim comparer = StringComparer.Create(culture, Not matchCase)
            For Each key In keys
                If key Is Nothing Then Throw New ArgumentException("Expected a sort field.", NameOf(keys))
                Dim offset = key.ColumnIndex
                If key.ColumnName IsNot Nothing AndAlso columns IsNot Nothing Then
                    offset = Array.FindIndex(columns, Function(name) String.Equals(name, key.ColumnName, StringComparison.OrdinalIgnoreCase))
                End If
                If offset < 0 OrElse offset >= width Then Throw New ArgumentException("Expected sort fields within the range.", NameOf(keys))
                If valuesOnly AndAlso (key.Criterion <> ExcelSortCriterion.Value OrElse key.CustomOrder IsNot Nothing) Then
                    Throw UnsupportedOperation("Using a custom or visual key in SortRangeValues. Use SortRange or SortExcelTable")
                End If
                If key.Criterion = ExcelSortCriterion.Icon AndAlso
                   (Not ClassicIconSets.Contains(key.IconSet) OrElse key.IconIndex >= AscW(key.IconSet(0)) - AscW("0"c)) Then
                    Throw UnsupportedOperation("Sorting by a non-classic icon set or an invalid icon index")
                End If
                Dim ranks As Dictionary(Of String, Integer) = Nothing
                If key.CustomOrder IsNot Nothing Then
                    ranks = New Dictionary(Of String, Integer)(comparer)
                    For index = 0 To key.CustomOrder.Count - 1
                        Dim value = key.CustomOrder(index)
                        If ranks.ContainsKey(value) Then Throw New ArgumentException("Expected distinct custom sort values.", NameOf(keys))
                        ranks.Add(value, index)
                    Next
                End If
                fields.Add(New ResolvedSortField(key, offset, ranks))
            Next
            Return fields.ToArray()
        End Function

        Private Shared Function CompareSortField(field As ResolvedSortField, left As Object, right As Object,
                                                 comparer As CompareInfo, matchCase As Boolean) As Integer
            If field.CustomRanks IsNot Nothing Then
                Dim leftRank, rightRank As Integer
                Dim leftListed = TypeOf left Is String AndAlso field.CustomRanks.TryGetValue(CStr(left), leftRank)
                Dim rightListed = TypeOf right Is String AndAlso field.CustomRanks.TryGetValue(CStr(right), rightRank)
                If leftListed <> rightListed Then Return If(leftListed, -1, 1)
                If leftListed Then Return If(field.Key.Descending, rightRank.CompareTo(leftRank), leftRank.CompareTo(rightRank))
            End If
            Return CompareSortValues(left, right, comparer, field.Key.Descending, matchCase)
        End Function

        Private Function ReadVisualSortKey(cell As ExcelCell, key As ExcelSortKey, palette As String(),
                                           rules As ConditionalDisplayRule(), ByRef calculation As FormulaCalculation) As Boolean
            Dim appearance = ResolveConditionalAppearance(rules, cell, Not CalculationModuleDisabled, calculation, palette)
            If key.Criterion = ExcelSortCriterion.Icon Then
                Return Not (String.Equals(appearance.IconSet, key.IconSet, StringComparison.Ordinal) AndAlso appearance.IconIndex = key.IconIndex)
            End If
            Dim style = GetCellFormatting(cell)
            For index = appearance.Styles.Count - 1 To 0 Step -1
                OverlayRuleStyle(style, appearance.Styles(index))
            Next
            Dim stored = If(key.Criterion = ExcelSortCriterion.CellColor, style.FillStyleColor, style.FontStyleColor)
            Dim rgb = If(key.Criterion = ExcelSortCriterion.CellColor, style.FillColor, style.FontColor)
            If stored Is Nothing AndAlso rgb.HasValue AndAlso Not rgb.Value.IsEmpty Then stored = New ExcelStyleColor(rgb.Value)
            Dim requested = CssDesignColor(key.SortColor, palette)
            If requested Is Nothing Then Throw UnsupportedOperation("Sorting by a color without a resolved RGB value")
            Return Not String.Equals(requested, CssDesignColor(stored, palette), StringComparison.OrdinalIgnoreCase)
        End Function

        Private Sub WriteSortKeyCondition(condition As SortCondition, key As ExcelSortKey, ByRef styles As Stylesheet)
            If key.Descending Then condition.Descending = True
            If key.CustomOrder IsNot Nothing Then condition.CustomList = EncodeText(String.Join(",", key.CustomOrder))
            Select Case key.Criterion
                Case ExcelSortCriterion.CellColor, ExcelSortCriterion.FontColor
                    Dim byFill = key.Criterion = ExcelSortCriterion.CellColor
                    condition.SortBy = If(byFill, SortByValues.CellColor, SortByValues.FontColor)
                    Dim differential As New DifferentialFormat()
                    If byFill Then
                        differential.Fill = New Fill(New PatternFill(WriteStyleColor(New ForegroundColor(), key.SortColor),
                            New BackgroundColor With {.Indexed = 65UI}) With {.PatternType = PatternValues.Solid})
                    Else
                        differential.Font = New Font(WriteStyleColor(New Color(), key.SortColor))
                    End If
                    If styles Is Nothing Then
                        styles = If(DirectCast(CurrentStyles?.CloneNode(True), Stylesheet), New Stylesheet())
                        InitializeCellFormats(styles)
                    End If
                    If styles.DifferentialFormats Is Nothing Then styles.DifferentialFormats = New DifferentialFormats()
                    Dim entries = styles.DifferentialFormats.Elements(Of DifferentialFormat)().ToArray()
                    Dim index = Array.FindIndex(entries, Function(item) item.OuterXml = differential.OuterXml)
                    condition.FormatId = If(index >= 0, CUInt(index), WorksheetStyleTransfer.AppendStyleRecord(styles.DifferentialFormats, differential))
                Case ExcelSortCriterion.Icon
                    condition.SortBy = SortByValues.Icon
                    condition.IconSet = New IconSetValues(key.IconSet)
                    condition.IconId = CUInt(key.IconIndex)
            End Select
        End Sub

    End Class

End Namespace
