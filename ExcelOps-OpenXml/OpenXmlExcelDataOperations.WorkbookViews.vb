Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the saved worksheet selections of the workbook's windows.</summary>
        ''' <returns>Windows in zero-based package order, with sheet names and the minimized flag. A workbook without window metadata has one default window.</returns>
        Public Function GetWorkbookViews() As IReadOnlyList(Of (Index As Integer, ActiveSheet As String, FirstVisibleTab As String, Minimized As Boolean))
            Using LockWorkbookOperation()
                Dim sheets = WorkbookSheets()
                Dim views = WorkbookPart.Workbook.BookViews?.Elements(Of WorkbookView)().ToArray()
                If views Is Nothing OrElse views.Length = 0 Then views = {New WorkbookView()}
                Return Array.AsReadOnly(views.Select(
                    Function(view, index) (index, WorkbookViewSheetName(sheets, view.ActiveTab),
                                            WorkbookViewSheetName(sheets, view.FirstSheet), If(view.Minimized?.Value, False))).ToArray())
            End Using
        End Function

        ''' <summary>Selects a visible worksheet in an existing workbook window.</summary>
        ''' <param name="sheetName">Name of the worksheet to select.</param>
        ''' <param name="workbookViewIndex">Zero-based index of the saved workbook window.</param>
        Public Sub SelectSheetInWorkbookView(sheetName As String, workbookViewIndex As Integer)
            Using LockWorkbookOperation()
                Dim sheets = WorkbookSheets()
                Dim selected = FindSheet(sheetName)
                GetWorksheetPart(sheetName)
                SelectVisibleWorksheet(sheets, selected, workbookViewIndex)
            End Using
        End Sub

        ''' <summary>Reads named custom views and the worksheets whose settings are stored for each view.</summary>
        ''' <returns>Named custom views in package order. Active sheet names come from sheet identifiers rather than tab order.</returns>
        Public Function GetCustomWorkbookViews() As IReadOnlyList(Of (Id As Guid, Name As String, ActiveSheet As String, IncludesPrintSettings As Boolean,
                                                                     IncludesHiddenRowsAndColumns As Boolean, Worksheets As IReadOnlyList(Of String)))
            Using LockWorkbookOperation()
                Dim custom = WorkbookPart.Workbook.GetFirstChild(Of CustomWorkbookViews)()
                Dim sheets = WorkbookSheets()
                Dim related As New Dictionary(Of Guid, List(Of String))
                For Each sheet In sheets
                    Dim part = TryCast(WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                    Dim entries = part?.Worksheet?.GetFirstChild(Of CustomSheetViews)()?.Elements(Of CustomSheetView)()
                    If entries Is Nothing Then Continue For
                    For Each view In entries
                        Dim id = Guid.Parse(view.Guid.Value)
                        If Not related.ContainsKey(id) Then related.Add(id, New List(Of String))
                        If Not related(id).Contains(sheet.Name.Value) Then related(id).Add(sheet.Name.Value)
                    Next
                Next
                Return Array.AsReadOnly(If(custom?.Elements(Of CustomWorkbookView)(), Enumerable.Empty(Of CustomWorkbookView)()).Select(
                    Function(view)
                        Dim id = Guid.Parse(view.Guid.Value)
                        Dim active = sheets.FirstOrDefault(Function(sheet) sheet.SheetId.Value = If(view.ActiveSheetId?.Value, 0UI))
                        Dim names As IReadOnlyList(Of String) = Array.AsReadOnly(If(related.ContainsKey(id), related(id).ToArray(), Array.Empty(Of String)()))
                        Return (id, view.Name.Value, active?.Name?.Value, If(view.IncludePrintSettings?.Value, True),
                                If(view.IncludeHiddenRowColumn?.Value, True), names)
                    End Function).ToArray())
            End Using
        End Function

        Private Function RequireWorkbookWindow(index As Integer, createDefault As Boolean) As WorkbookView
            If index < 0 Then Throw New ArgumentOutOfRangeException(NameOf(index))
            If index = 0 AndAlso createDefault Then Return GetOrCreateFirstWorkbookView()
            Dim view = WorkbookPart.Workbook.BookViews?.Elements(Of WorkbookView)().ElementAtOrDefault(index)
            If view Is Nothing AndAlso index > 0 Then Throw New ArgumentOutOfRangeException(NameOf(index))
            Return view
        End Function

        Private Shared Function WorkbookViewSheetName(sheets As List(Of Sheet), index As UInt32Value) As String
            Dim position = If(index Is Nothing OrElse index.InnerText = "-1", 0UI, index.Value)
            If position >= CUInt(sheets.Count) Then Return Nothing
            Return sheets(CInt(position)).Name?.Value
        End Function

    End Class

End Namespace
