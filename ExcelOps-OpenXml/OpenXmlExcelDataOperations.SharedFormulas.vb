Imports System.IO
Imports System.Runtime.CompilerServices
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        ' Replaced sheet data and retired workbook snapshots never reuse their lookup indexes.
        Private ReadOnly _sharedFormulaIndexes As New ConditionalWeakTable(Of SheetData, Dictionary(Of UInteger, Lazy(Of SharedFormulaGroup)))

        Private Function LookupSharedFormulaGroup(data As SheetData, index As UInteger) As SharedFormulaGroup
            Dim group As Lazy(Of SharedFormulaGroup) = Nothing
            Dim groups = _sharedFormulaIndexes.GetValue(data, AddressOf IndexSharedFormulaAnchors)
            Return If(groups.TryGetValue(index, group), group.Value, Nothing)
        End Function

        Private Shared Function IndexSharedFormulaAnchors(data As SheetData) As Dictionary(Of UInteger, Lazy(Of SharedFormulaGroup))
            ' Validate a group when first used so an unrelated malformed group cannot prevent lookup.
            Return data.Descendants(Of Cell)().
                Where(Function(cell)
                          Dim formula = cell.CellFormula
                          Return formula?.SharedIndex IsNot Nothing AndAlso
                              If(formula.FormulaType?.Value, CellFormulaValues.Normal) = CellFormulaValues.Shared AndAlso
                              Not String.IsNullOrEmpty(formula.Text)
                      End Function).
                GroupBy(Function(cell) cell.CellFormula.SharedIndex.Value).
                ToDictionary(Function(group) group.Key,
                             Function(group) New Lazy(Of SharedFormulaGroup)(Function() ReadSharedFormulaGroups(group)(group.Key)))
        End Function

        Private Function ExpandSharedFormulas(source As SheetData, sheetName As String, tableNames As HashSet(Of String),
                                              Optional allowSpillReferences As Boolean = False) As SheetData
            If Not source.Descendants(Of CellFormula)().Any(Function(formula) If(formula.FormulaType?.Value, CellFormulaValues.Normal) = CellFormulaValues.Shared) Then Return source
            Dim data = DirectCast(source.CloneNode(True), SheetData)
            Dim groups = ReadSharedFormulaGroups(source.Descendants(Of Cell)())
            For Each cell In data.Descendants(Of Cell)()
                Dim formula = cell.CellFormula
                If If(formula?.FormulaType?.Value, CellFormulaValues.Normal) <> CellFormulaValues.Shared Then Continue For
                Dim address = ReadSharedCellAddress(cell)
                Dim text = ResolveSharedFormulaText(formula, groups, sheetName, address.Row, address.Column, tableNames, allowSpillReferences)
                MakeIndividualFormula(formula, text)
            Next
            Return data
        End Function

        Private Sub ExpandSharedFormulaForCellEdit(part As WorksheetPart, sheetName As String, formula As CellFormula)
            If If(formula?.FormulaType?.Value, CellFormulaValues.Normal) <> CellFormulaValues.Shared Then Return
            If formula.SharedIndex Is Nothing Then Throw New InvalidDataException("A shared formula has no group index.")

            Dim cells = SharedFormulaCells(GetSheetData(part), formula.SharedIndex.Value).ToArray()
            Dim group = ReadSharedFormulaGroups(cells)
            Dim individual = cells.Select(
                Function(cell)
                    Dim address = ReadSharedCellAddress(cell)
                    Dim text = ResolveSharedFormulaText(cell.CellFormula, group, sheetName, address.Row, address.Column, Nothing, True)
                    Return (Formula:=cell.CellFormula, Text:=text)
                End Function).ToArray()
            For Each item In individual
                MakeIndividualFormula(item.Formula, item.Text)
            Next
            InvalidateGroupedFormulaRanges(part)
        End Sub

        Private Shared Function SharedFormulaCells(data As SheetData, groupIndex As UInteger) As IEnumerable(Of Cell)
            Return data.Descendants(Of Cell)().Where(
                Function(cell) cell.CellFormula?.SharedIndex IsNot Nothing AndAlso cell.CellFormula.SharedIndex.Value = groupIndex AndAlso
                    If(cell.CellFormula.FormulaType?.Value, CellFormulaValues.Normal) = CellFormulaValues.Shared)
        End Function

        Private NotInheritable Class SharedFormulaGroup
            Friend ReadOnly First As ReferenceEndpoint
            Friend ReadOnly Last As ReferenceEndpoint
            Friend ReadOnly Anchor As ReferenceEndpoint
            Friend ReadOnly Formula As String

            Friend Sub New(first As ReferenceEndpoint, last As ReferenceEndpoint, anchor As ReferenceEndpoint, formula As String)
                Me.First = first
                Me.Last = last
                Me.Anchor = anchor
                Me.Formula = formula
            End Sub
        End Class

        Private Shared Function ReadSharedFormulaGroups(cells As IEnumerable(Of Cell)) As Dictionary(Of UInteger, SharedFormulaGroup)
            Dim groups As New Dictionary(Of UInteger, SharedFormulaGroup)
            For Each cell In cells
                Dim formula = cell.CellFormula
                If If(formula?.FormulaType?.Value, CellFormulaValues.Normal) <> CellFormulaValues.Shared Then Continue For
                If formula.SharedIndex Is Nothing Then Throw New InvalidDataException("A shared formula has no group index.")
                If String.IsNullOrEmpty(formula.Text) Then Continue For
                Dim area = ReadStructuralRange(formula.Reference?.Value)
                Dim anchor = ReadSharedCellAddress(cell)
                If anchor.Row < area.First.Row OrElse anchor.Row > area.Last.Row OrElse
                   anchor.Column < area.First.Column OrElse anchor.Column > area.Last.Column Then
                    Throw New InvalidDataException("A shared formula anchor lies outside its group.")
                End If
                If groups.ContainsKey(formula.SharedIndex.Value) Then
                    Throw New InvalidDataException("A shared formula group has multiple anchors.")
                End If
                groups.Add(formula.SharedIndex.Value, New SharedFormulaGroup(area.First, area.Last, anchor, formula.Text))
            Next
            Return groups
        End Function

        Private Function ResolveSharedFormulaText(formula As CellFormula, groups As Dictionary(Of UInteger, SharedFormulaGroup),
                                                  sheetName As String, row As Integer, column As Integer, tableNames As HashSet(Of String),
                                                  allowSpillReferences As Boolean) As String
            Dim group As SharedFormulaGroup = Nothing
            If formula.SharedIndex IsNot Nothing Then groups.TryGetValue(formula.SharedIndex.Value, group)
            Return ResolveSharedFormulaText(group, sheetName, row, column, tableNames, allowSpillReferences)
        End Function

        Private Function ResolveSharedFormulaText(group As SharedFormulaGroup, sheetName As String, row As Integer, column As Integer,
                                                  tableNames As HashSet(Of String), allowSpillReferences As Boolean) As String
            If group Is Nothing OrElse
                row < group.First.Row OrElse row > group.Last.Row OrElse column < group.First.Column OrElse column > group.Last.Column Then
                Throw New InvalidDataException("A shared formula cell lies outside its group.")
            End If
            If row = group.Anchor.Row AndAlso column = group.Anchor.Column Then Return group.Formula
            Return RewriteFormula(group.Formula, sheetName, sheetName, Nothing, Nothing, False, tableNames,
                                  copyRowOffset:=row - group.Anchor.Row, copyColumnOffset:=column - group.Anchor.Column,
                                  allowSpillReferences:=allowSpillReferences)
        End Function

        Private Shared Function ReadSharedCellAddress(cell As Cell) As ReferenceEndpoint
            Dim reference = cell.CellReference?.Value
            If String.IsNullOrEmpty(reference) Then Throw New InvalidDataException("A shared formula cell is missing its address.")
            Dim tokenEnd As Integer
            Dim endpoint = ReadEndpoint(reference, 0, tokenEnd)
            If endpoint Is Nothing OrElse Not endpoint.IsCell OrElse tokenEnd <> reference.Length Then
                Throw New InvalidDataException("Invalid shared formula cell address: " & reference)
            End If
            Return endpoint
        End Function

        Private Shared Sub MakeIndividualFormula(formula As CellFormula, text As String)
            formula.FormulaType = Nothing
            formula.SharedIndex = Nothing
            formula.Reference = Nothing
            formula.Text = text
        End Sub

    End Class

End Namespace
