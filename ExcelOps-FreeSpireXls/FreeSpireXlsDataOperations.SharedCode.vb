Option Strict On
Option Explicit On

'NOTE:    THIS FILE IS UPDATED IN DIRECTORY ExcelOps-FreeSpireXls FIRST AND COPIED TO ExcelOps-SpireXls AFTERWARDS
'SEE:     clone-build-files.cmd/.sh/.ps1
'WARNING: PLEASE CHANGE THIS FILE ONLY AT REQUIRED LOCATION, OR CHANGES WILL BE LOST!

Imports System.ComponentModel
Imports System.Data
Imports System.Drawing
Imports System.IO
Imports System.IO.Compression
Imports System.Runtime.InteropServices
Imports System.Xml.Linq
Imports Spire
Imports Spire.Xls
Imports Spire.Xls.Charts
Imports Spire.Xls.Collections

Namespace ExcelOps
    Partial Public Class FreeSpireXlsDataOperations
        Inherits ExcelDataOperationsBase

        ''' <inheritdoc/>
        Protected Overrides Function GetCustomPropertyNamesCore() As IReadOnlyList(Of String)
            Dim properties = Workbook.CustomDocumentProperties
            Return Enumerable.Range(0, properties.Count).Select(Function(index) properties(index).Name).ToArray()
        End Function

        ''' <inheritdoc/>
        Protected Overrides Function GetCustomPropertyValueCore(name As String) As Object
            Return FindCustomDocumentProperty(name)?.Value
        End Function

        ''' <inheritdoc/>
        Protected Overrides Sub SetCustomPropertyValueCore(name As String, value As String)
            Dim item = FindCustomDocumentProperty(name)
            If item Is Nothing Then
                Workbook.CustomDocumentProperties.Add(name, value)
            Else
                If item.LinkToContent Then Throw New NotSupportedException(EngineName & " does not support replacing a linked custom document property.")
                item.Text = value
            End If
        End Sub

        Private Function FindCustomDocumentProperty(name As String) As Spire.Xls.Core.[Interface].IDocumentProperty
            Dim properties = Workbook.CustomDocumentProperties
            Return Enumerable.Range(0, properties.Count).Select(Function(index) properties(index)).
                FirstOrDefault(Function(item) String.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase))
        End Function

        Private _Workbook As Spire.Xls.Workbook
        ''' <summary>
        ''' Gets the underlying Spire workbook instance.
        ''' </summary>
        ''' <value>The underlying workbook instance.</value>
        Public ReadOnly Property Workbook As Spire.Xls.Workbook
            Get
                If Me._Workbook Is Nothing Then
                    Throw New InvalidOperationException("Workbook has already been closed")
                End If
                Return Me._Workbook
            End Get
        End Property

        Private _emptyWorksheetPlaceholder As Worksheet

        ''' <inheritdoc/>
        Public Overrides Sub Close()
            If Me.IsClosed = False Then Me._Workbook.Dispose()
            Me._Workbook = Nothing
            _emptyWorksheetPlaceholder = Nothing
        End Sub

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property IsClosed As Boolean
            Get
                Return Me._Workbook Is Nothing
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides Sub PrepareVbaForSave(destination As String)
            Select Case Path.GetExtension(destination)?.ToLowerInvariant()
                Case ".xlsx", ".xltx", ".xlsm", ".xltm", ".xls", ".xlsb", ".ods"
                    MyBase.PrepareVbaForSave(destination)
                Case Else
                    Throw New NotSupportedException(EngineName & " workbook save does not support the destination extension '" & Path.GetExtension(destination) & "'.")
            End Select
            If HasVbaProject Then
                If String.Equals(Path.GetExtension(destination), ".xltm", StringComparison.OrdinalIgnoreCase) AndAlso
                    Not String.IsNullOrEmpty(PasswordForOpening) Then
                    Throw New NotSupportedException(EngineName & " cannot save a password-encrypted .xltm template containing VBA.")
                End If
                If String.Equals(Path.GetExtension(destination), ".ods", StringComparison.OrdinalIgnoreCase) Then
                    Throw New NotSupportedException("Remove the VBA project using RemoveVbaProject() before saving as .ods.")
                End If
            End If
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub SaveInternal(cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            SaveWorkbook(Me.FilePath)
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub SaveInternal_ApplyCachedCalculationOption(cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            MyBase.SaveInternal_ApplyCachedCalculationOption(cachedCalculationsOption)
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub SaveAsInternal(fileName As String, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            SaveWorkbook(fileName)
            Me.SetWorkbookFilePath(New FileInfo(fileName).FullName)
        End Sub

        Private Sub SaveWorkbook(fileName As String)
            EnsureVisibleSheetForSave(requireWorksheet:=_emptyWorksheetPlaceholder IsNot Nothing)
            Me.Workbook.OpenPassword = Me.PasswordForOpening

            Dim extension = Path.GetExtension(fileName).ToLowerInvariant()
            If HasVbaProject AndAlso String.IsNullOrEmpty(PasswordForOpening) AndAlso
                (extension = ".xlsm" OrElse extension = ".xltm" OrElse extension = ".xlsb") Then
                SaveVbaPackage(fileName, extension)
            Else
                Me.Workbook.SaveToFile(fileName)
            End If
        End Sub

        Private Sub SaveVbaPackage(fileName As String, extension As String)
            Dim template = extension = ".xltm"
            Dim stagingExtension = If(template, ".xlsm", extension)
            Dim temporaryPath = Path.Combine(Path.GetDirectoryName(fileName), Guid.NewGuid().ToString("N") & stagingExtension)
            Try
                Workbook.SaveToFile(temporaryPath)
                Using archive = New ZipArchive(File.Open(temporaryPath, FileMode.Open, FileAccess.ReadWrite), ZipArchiveMode.Update)
                    If archive.GetEntry("xl/vbaProject.bin") Is Nothing Then
                        Throw New NotSupportedException(EngineName & " could not preserve the VBA project in '" & extension & "'.")
                    End If

                    If template Then
                        ' The Spire SDK serializes a VBA template as a macro-enabled workbook.
                        ' These two SpreadsheetML formats use the same workbook and VBA parts.
                        Dim types = archive.GetEntry("[Content_Types].xml")
                        Dim manifest As XDocument
                        Using input = types.Open()
                            manifest = XDocument.Load(input)
                        End Using
                        Dim workbookType = manifest.Root.Elements().Single(Function(element) CStr(element.Attribute("PartName")) = "/xl/workbook.xml")
                        workbookType.SetAttributeValue("ContentType", "application/vnd.ms-excel.template.macroEnabled.main+xml")
                        types.Delete()
                        Using output = archive.CreateEntry("[Content_Types].xml").Open()
                            manifest.Save(output)
                        End Using
                    End If
                End Using
                If File.Exists(fileName) Then
                    File.Replace(temporaryPath, fileName, Nothing)
                Else
                    File.Move(temporaryPath, fileName)
                End If
            Finally
                File.Delete(temporaryPath)
            End Try
        End Sub

        ''' <summary>
        ''' Setter for workbook filename in SpireXls.
        ''' </summary>
        ''' <param name="fileName"></param>
        ''' <remarks>WORKAROUND FEATURE: required for methods
        ''' <list type="bullet">
        ''' <item>RemoveVbaProject() to reset filepath in workbook</item>
        ''' <item>SaveAs() to set the filepath in workbook also for 2nd and following times (original manufacturer logic sets the file path once and never updates it any more!)</item>
        ''' </list></remarks>
        Private Sub SetWorkbookFilePath(fileName As String)
            Dim XlsWorkbookMembers = CompuMaster.Reflection.NonPublicInstanceMembers.GetMembers(Of System.Reflection.FieldInfo)(Me.Workbook.GetType, GetType(Spire.Xls.Core.Spreadsheet.XlsWorkbook))
            If XlsWorkbookMembers.Count <> 1 Then
                Throw New NotSupportedException("Spire.Xls incompatibility, please open an issue at https://github.com/CompuMasterGmbH/CompuMaster.Excel")
            End If
            Dim XlsWb = CompuMaster.Reflection.NonPublicInstanceMembers.InvokeFieldGet(Of Spire.Xls.Core.Spreadsheet.XlsWorkbook)(Me.Workbook, Me.Workbook.GetType, XlsWorkbookMembers(0).Name)
            Dim pi = CompuMaster.Reflection.PublicInstanceMembers.GetMembers(Of System.Reflection.PropertyInfo)(XlsWb.GetType, "FullFileName")
            Dim p = pi.GetSetMethod(True) 'NOTE: property-setter is non-public, while the property and its getter is public!
            p.Invoke(XlsWb, New Object() {CompuMaster.Data.Utils.StringNotEmptyOrAlternativeValue(fileName, "/")}) 'WORKAROUND: Setter indirectly calls System.IO.Path.GetDirectoryName which crashed on empty string -> requires property WorkbookFileName to consider "/" as null/Nothing
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>WARNING: The file path might not reflect the expected value because it changed in background due to a workaround required for <see cref="RemoveVbaProject"/></remarks>
        Protected Overrides ReadOnly Property WorkbookFilePath As String
            Get
                If Me.IsClosed Then
                    Return Nothing
                ElseIf Me.Workbook.FileName = "/" Then 'WORKAROUND DEPENDENCY: required for RemoveVbaProject to reset workbook filename to blank value
                    Return Nothing
                Else
                    Return CompuMaster.Data.Utils.StringNotEmptyOrNothing(Me.Workbook.FileName)
                End If
            End Get
        End Property

        ''' <inheritdoc/>
        ''' <remarks>WARNING: due to lack of engine feature, the order is always: 1st worksheets, 2nd chart sheets</remarks>
        Public Overrides Function SheetNames() As List(Of String)
            Dim Result = WorkSheetNames()
            For MyCounter As Integer = 0 To Me.Workbook.Chartsheets.Count - 1
                Result.Add(Me.Workbook.Chartsheets(MyCounter).Name)
            Next
            Return Result
        End Function

        ''' <inheritdoc/>
        Public Overrides Function WorkSheetNames() As List(Of String)
            Dim Result As New List(Of String)
            For MyCounter As Integer = 0 To Me.Workbook.Worksheets.Count - 1
                Dim sheet = Me.Workbook.Worksheets(MyCounter)
                If sheet IsNot _emptyWorksheetPlaceholder Then Result.Add(sheet.Name)
            Next
            Return Result
        End Function

        ''' <inheritdoc/>
        Public Overrides Function ChartSheetNames() As List(Of String)
            Dim Result As New List(Of String)
            For MyCounter As Integer = 0 To Me.Workbook.Chartsheets.Count - 1
                Result.Add(Me.Workbook.Chartsheets(MyCounter).Name)
            Next
            Return Result
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub CleanupRangeNames()
            Dim NamesToRemove As New List(Of String)
            For Each namedRange As Spire.Xls.Core.INamedRange In Me.Workbook.NameRanges
                NamesToRemove.Add(namedRange.Name)
            Next
            For Each Name As String In NamesToRemove
                Me.Workbook.NameRanges.Remove(Name)
            Next

            For Each worksheet In Me.Workbook.Worksheets
                Dim NamesInWorksheetToRemove As New List(Of String)
                For Each namedRange As Spire.Xls.Core.INamedRange In worksheet.Names
                    NamesInWorksheetToRemove.Add(namedRange.Name)
                Next
                For Each Name As String In NamesInWorksheetToRemove
                    worksheet.Names.Remove(Name)
                Next
            Next
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValue(Of T)(cell As ExcelCell) As T
            Try
                Dim CurrentCell = Me.Workbook.Worksheets.Item(cell.SheetName).Range(cell.RowNumber, cell.ColumnNumber)
                Select Case GetType(T)
                    Case GetType(Integer), GetType(Long), GetType(Byte), GetType(Double), GetType(Decimal), GetType(Boolean)
                        If Trim(CurrentCell.DisplayedText) = Nothing Then
                            Return Nothing
                        ElseIf CurrentCell.HasFormula Then
                            Return CType(CType(CurrentCell.FormulaValue, Object), T)
                        ElseIf CurrentCell.IsBlank Then
                            Return Nothing
                        ElseIf CurrentCell.HasBoolean Then
                            Return CType(CType(CurrentCell.BooleanValue, Object), T)
                        Else
                            Return CType(CurrentCell.Value2, T)
                        End If
                    Case GetType(String)
                        If CurrentCell.HasError Then
                            Return CType(CType(CurrentCell.ErrorValue, Object), T)
                        ElseIf CurrentCell.HasFormula Then
                            Return CType(CType(CurrentCell.FormulaValue, Object), T)
                        ElseIf CurrentCell.IsBlank Then
                            Return Nothing
                        ElseIf CurrentCell.HasBoolean Then
                            Return CType(CType(CurrentCell.BooleanValue, Object), T)
                        Else
                            Return CType(CType(CurrentCell.DisplayedText, Object), T)
                        End If
                    Case GetType(Object)
                        If CurrentCell.HasError Then
                            Return CType(CType(CurrentCell.ErrorValue, Object), T)
                        ElseIf CurrentCell.HasFormula Then
                            Return CType(CType(CurrentCell.FormulaValue, Object), T)
                        ElseIf CurrentCell.IsBlank Then
                            Return Nothing
                        ElseIf CurrentCell.HasBoolean Then
                            Return CType(CType(CurrentCell.BooleanValue, Object), T)
                        Else
                            Return CType(CurrentCell.Value2, T)
                        End If
                    Case Else
                        If CurrentCell.HasError Then
                            Return CType(CType(CurrentCell.ErrorValue, Object), T)
                        ElseIf CurrentCell.HasFormula Then
                            Return CType(CType(CurrentCell.FormulaValue, Object), T)
                        ElseIf CurrentCell.IsBlank Then
                            Return Nothing
                        ElseIf CurrentCell.HasBoolean Then
                            Return CType(CType(CurrentCell.BooleanValue, Object), T)
                        Else
                            Return CType(CurrentCell.Value2, T)
                        End If
                End Select
            Catch ex As InvalidCastException
                Throw New System.FormatException("Value """ & Me.LookupCellFormattedText(cell) & """ in cell """ & cell.Address(True) & """ can't be converted to " & GetType(T).Name, ex)
            Catch ex As FormatException
                Throw New System.FormatException("Value """ & Me.LookupCellFormattedText(cell) & """ in cell """ & cell.Address(True) & """ can't be converted to " & GetType(T).Name, ex)
            End Try
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormat(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Return Utils.StringNotEmptyOrNothing(Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).Style.NumberFormat)
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValue(Of T)(sheetName As String, rowIndex As Integer, columnIndex As Integer) As T
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Return ReadLegacyCellValue(Of T)(New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All))
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        Public Overrides Function TryLookupCellValue(Of T As Structure)(cell As ExcelCell) As T?
            Try
                Return ReadLegacyCellValue(Of T)(cell)
            Catch ex As Exception
                Return Nothing
            End Try
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        Public Overrides Function TryLookupCellValue(Of T As Structure)(sheetName As String, rowIndex As Integer, columnIndex As Integer) As T?
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Return Me.TryLookupCellValue(Of T)(New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All))
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValueAsObject(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Object
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.Workbook.Worksheets.Item(sheetName) Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            Return Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).Value2
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormula(cell As ExcelCell) As String
            If Me.Workbook.Worksheets.Item(cell.SheetName) Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(cell), "Sheet not found: " & cell.SheetName)
            Dim Result As String = Utils.StringNotEmptyOrNothing(Me.Workbook.Worksheets.Item(cell.SheetName).Range(cell.RowNumber, cell.ColumnNumber).Formula)
            If Result <> Nothing Then
                If Result(0) <> "=" Then Throw New InvalidCastException("Formula must always begin with '=' character internally")
                Return Result.Substring(1)
            Else
                Return Result
            End If
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.Workbook.Worksheets.Item(sheetName) Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            If rowIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rowIndex), "RowIndex " & rowIndex & " must be equal or bigger than 0")
            If columnIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex), "ColumnIndex " & columnIndex & " must be equal or bigger than 0")
            Dim Result As String = Utils.StringNotEmptyOrNothing(Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).Formula)
            If Result <> Nothing Then
                If Result(0) <> "=" Then Throw New InvalidCastException("Formula must always begin with '=' character internally")
                Return Result.Substring(1)
            Else
                Return Result
            End If
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellIsLocked(cell As ExcelCell) As Boolean
            Return Me.Workbook.Worksheets.Item(cell.SheetName).Range(cell.RowNumber, cell.ColumnNumber).Style.Locked
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellIsLocked(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Return Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).Style.Locked
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub WriteCellValue(Of T)(cell As ExcelCell, value As T)
            Me.Workbook.Worksheets.Item(cell.SheetName).Range(cell.Address).ClearContents()
            Me.Workbook.Worksheets.Item(cell.SheetName).Range(cell.Address).Value2 = value
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub WriteCellValue(Of T)(sheetName As String, rowIndex As Integer, columnIndex As Integer, value As T)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).ClearContents()
            Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).Value2 = value
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub WriteCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer, formula As String, immediatelyCalculateCellValue As Boolean)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).Formula = formula
            If immediatelyCalculateCellValue Then
                Me.RecalculateCell(sheetName, rowIndex, columnIndex)
            Else
                Me.RecalculationRequired = True
            End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RecalculateCell(sheetName As String, rowIndex As Integer, columnIndex As Integer, throwExceptionOnCalculationError As Boolean)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).CalculateAllValue()
            If throwExceptionOnCalculationError AndAlso Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).HasError Then
                Dim Cell As New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All)
                Throw New NotSupportedException("Epplus calculation at " & Cell.Address(True) & " resulted in #" & UCase(Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).ErrorValue) & "!" & " for formula =" & Me.LookupCellFormula(Cell))
            End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RecalculateSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.CalculationModuleDisabled Then Throw New InvalidOperationException("Calculation engine is disabled, requested recalculation failed")
            Me.Workbook.Worksheets.Item(sheetName).CalculateAllValue()
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub CreateWorkbook()
            Me._Workbook = New Spire.Xls.Workbook
            Me.Workbook.Worksheets(0).Name = "Sheet1"
            For MyCounter As Integer = Me.Workbook.Worksheets.Count - 1 To 1 Step -1
                Me.Workbook.Worksheets.RemoveAt(MyCounter)
            Next
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub LoadWorkbook(file As System.IO.FileInfo)
            Me._Workbook = New Spire.Xls.Workbook
            Me.Workbook.OpenPassword = Me.PasswordForOpening
            Try
                Select Case file.Extension.ToLowerInvariant()
                    Case ".xlsm", ".xltm"
                        Using input = file.OpenRead()
                            If LoadPackageWithRelativeVbaTarget(input) Then
                                SetWorkbookFilePath(file.FullName)
                                Return
                            End If
                        End Using
                End Select
                Me.Workbook.LoadFromFile(file.FullName)
            Catch ex As Exception When IsPasswordProtectedFilePasswordMismatch(ex)
                Throw New FilePasswordProtectedMismatchException(file, ex)
            End Try
        End Sub

        Private Function LoadPackageWithRelativeVbaTarget(source As Stream) As Boolean
            If Not source.CanSeek OrElse source.Position <> 0 Then Return False

            ' Spire reads the VBA relationship but drops the binary on save when the
            ' relationship uses an absolute package URI, as in EPPlus4 output.
            Try
                If source.ReadByte() <> &H50 OrElse source.ReadByte() <> &H4B Then Return False
                source.Position = 0
                Const relationshipsPath As String = "xl/_rels/workbook.xml.rels"
                Dim relationships As XDocument
                Using archive As New ZipArchive(source, ZipArchiveMode.Read, leaveOpen:=True)
                    Dim entry = archive.GetEntry(relationshipsPath)
                    If entry Is Nothing Then Return False
                    Using input = entry.Open()
                        relationships = XDocument.Load(input)
                    End Using
                End Using
                Const vbaRelationship As String = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
                Dim vba = relationships.Root.Elements().FirstOrDefault(
                    Function(element) CStr(element.Attribute("Type")) = vbaRelationship AndAlso
                        CStr(element.Attribute("Target")) = "/xl/vbaProject.bin")
                If vba Is Nothing Then Return False

                vba.SetAttributeValue("Target", "vbaProject.bin")
                Using normalized As New MemoryStream()
                    source.Position = 0
                    source.CopyTo(normalized)
                    Using archive As New ZipArchive(normalized, ZipArchiveMode.Update, leaveOpen:=True)
                        archive.GetEntry(relationshipsPath).Delete()
                        Using output = archive.CreateEntry(relationshipsPath).Open()
                            relationships.Save(output)
                        End Using
                    End Using
                    normalized.Position = 0
                    Workbook.LoadFromStream(normalized)
                End Using
                Return True
            Finally
                source.Position = 0
            End Try
        End Function

        ''' <inheritdoc/>
        Protected Overrides Sub LoadWorkbook(data() As Byte)
            Dim ms As New MemoryStream()
            ms.Write(data, 0, data.Length)
            ms.Position = 0
            Me.LoadWorkbook(ms)
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub LoadWorkbook(data As IO.Stream)
            Me._Workbook = New Spire.Xls.Workbook
            Me.Workbook.OpenPassword = Me.PasswordForOpening
            Try
                If Not LoadPackageWithRelativeVbaTarget(data) Then Me.Workbook.LoadFromStream(data)
            Catch ex As Exception When IsPasswordProtectedFilePasswordMismatch(ex)
                Throw New FilePasswordProtectedMismatchException(CType(Nothing, String), ex)
            End Try
        End Sub

        Private Shared Function IsPasswordProtectedFilePasswordMismatch(ex As Exception) As Boolean
            Return ex IsNot Nothing AndAlso ex.Message IsNot Nothing AndAlso
                (ex.Message.IndexOf("Invalid password", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                 ex.Message.IndexOf("provide password", StringComparison.OrdinalIgnoreCase) >= 0)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupLastCell(sheetName As String) As ExcelOps.ExcelCell
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim Sheet As Worksheet = Me.Workbook.Worksheets.Item(sheetName)
            If Sheet Is Nothing Then Throw New NullReferenceException("Sheet """ & sheetName & """ doesn't exist in workbook")
            Dim CellRowIndex As Integer = Sheet.LastRow - 1
            Dim CellColIndex As Integer = Sheet.LastColumn - 1
            Return New ExcelOps.ExcelCell(sheetName, CellRowIndex, CellColIndex, Nothing)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupRowIndex(cell As ExcelOps.ExcelCell) As Integer
            Return cell.RowIndex
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupColumnIndex(cell As ExcelOps.ExcelCell) As Integer
            Return cell.ColumnIndex
        End Function

        Private Shared ReadOnly CellAddressInCalculatedColumn As New System.Text.RegularExpressions.Regex(
            "(?<![\w.])\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}(?![\w.])",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant)

        Private Sub ValidateStructuralReferenceCompatibility(sheet As Worksheet, start As Integer, shiftsRows As Boolean,
                                                             Optional stripStart As Integer = 0, Optional stripCount As Integer? = Nothing)
            If Me.LoadOptions.AllowKnownStructuralReferenceDifferences Then Return
            If Not stripCount.HasValue AndAlso sheet.Charts.Count > 0 Then
                RejectStructuralReferenceDifference("embedded chart placement may differ from Microsoft Excel after a row or column edit")
            End If
            If Me.Workbook.ExternalLinks.Count > 0 Then
                RejectStructuralReferenceDifference("the engine can shift the addresses of references to an external workbook during edits in this workbook")
            End If

            For Each worksheet As Worksheet In Me.Workbook.Worksheets
                For Each definition As Spire.Xls.Core.INamedRange In worksheet.Names
                    If Not definition.IsLocal Then Continue For
                    Dim range = definition.RefersToRange
                    If range Is Nothing OrElse Not String.Equals(range.Worksheet?.Name, sheet.Name, StringComparison.OrdinalIgnoreCase) Then Continue For
                    If CanAffectRange(range.Row - 1, range.Column - 1, range.LastRow - 1, range.LastColumn - 1, start, shiftsRows, stripStart, stripCount) Then
                        RejectStructuralReferenceDifference("a worksheet-scoped name refers to a range affected by the edit")
                    End If
                Next
            Next

            For Each table As Spire.Xls.Core.IListObject In sheet.ListObjects
                Dim range = table.Location
                If CanAffectRange(range.Row - 1, range.Column - 1, range.LastRow - 1, range.LastColumn - 1, start, shiftsRows, stripStart, stripCount) Then
                    RejectStructuralReferenceDifference("the edit can change or move a table, its filter, or its calculated columns")
                End If
                If table.Columns.Any(Function(column) Not String.IsNullOrEmpty(column.CalculatedFormula) AndAlso
                                     Not column.CalculatedFormula.Contains("["c) AndAlso CellAddressInCalculatedColumn.IsMatch(column.CalculatedFormula)) Then
                    RejectStructuralReferenceDifference("a calculated table column uses A1 references that may not be updated")
                End If
            Next

            For Each merged In Me.MergedCells(sheet.Name)
                Dim first = merged.AddressStart
                Dim last = merged.AddressEnd
                If Not CanAffectRange(first.RowIndex, first.ColumnIndex, last.RowIndex, last.ColumnIndex, start, shiftsRows, stripStart, stripCount) Then Continue For
                Dim firstInStrip = If(shiftsRows, first.ColumnIndex, first.RowIndex)
                Dim lastInStrip = If(shiftsRows, last.ColumnIndex, last.RowIndex)
                If stripCount.HasValue AndAlso (firstInStrip < stripStart OrElse lastInStrip >= CLng(stripStart) + stripCount.Value) Then
                    RejectStructuralReferenceDifference("the cell shift divides a merged range")
                End If
                If Not shiftsRows AndAlso Me.Workbook.Worksheets.Cast(Of Worksheet)().Any(Function(item) item.ListObjects.Count > 0) Then
                    RejectStructuralReferenceDifference("a column shift across a merged range can corrupt structured table references")
                End If
            Next
        End Sub

        Private Shared Function CanAffectRange(firstRow As Integer, firstColumn As Integer, lastRow As Integer, lastColumn As Integer,
                                               start As Integer, shiftsRows As Boolean, stripStart As Integer, stripCount As Integer?) As Boolean
            If start > If(shiftsRows, lastRow, lastColumn) Then Return False
            If Not stripCount.HasValue Then Return True
            Dim otherFirst = If(shiftsRows, firstColumn, firstRow)
            Dim otherLast = If(shiftsRows, lastColumn, lastRow)
            Return otherFirst < CLng(stripStart) + stripCount.Value AndAlso otherLast >= stripStart
        End Function

        Private Sub RejectStructuralReferenceDifference(reason As String)
            Throw New StructuralReferenceCompatibilityException(Me.EngineName, reason)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RemoveRows(sheetName As String, startRowIndex As Integer, rows As Integer, updateFormulasAndReferences As Boolean)
            Me.ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If rows < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rows), "Row number must be a positive value or zero")
            If rows = 0 Then Return
            Dim Sheet As Worksheet = Me.Workbook.Worksheets.Item(sheetName)
            If Sheet.Type <> ExcelSheetType.NormalWorksheet Then Throw New ArgumentException("Specified worksheet is not a data worksheet")
            ValidateStructuralReferenceCompatibility(Sheet, startRowIndex, shiftsRows:=True)
            Sheet.DeleteRow(startRowIndex + 1, rows)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AddColumn(sheetName As String, columnIndex As Integer, columns As Integer, updateFormulasAndReferences As Boolean)
            Me.ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If columns < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columns), "Column number must be a positive value or zero")
            If columns = 0 Then Return
            Dim Sheet As Worksheet = Me.Workbook.Worksheets.Item(sheetName)
            If Sheet.Type <> ExcelSheetType.NormalWorksheet Then Throw New ArgumentException("Specified worksheet is not a data worksheet")
            ValidateStructuralReferenceCompatibility(Sheet, columnIndex, shiftsRows:=False)
            Try
                Sheet.InsertColumn(columnIndex + 1, columns)
            Catch ex As Exception When ex.Message.IndexOf("Invalid Column name", StringComparison.OrdinalIgnoreCase) >= 0
                Throw New NotSupportedException(Me.EngineName & " doesn't support column insertion for this workbook structure (usual failure reasons: print titles, named ranges)", ex)
            End Try
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AddRow(sheetName As String, rowIndex As Integer, rows As Integer, updateFormulasAndReferences As Boolean)
            Me.ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If rows < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rows), "Row number must be a positive value or zero")
            If rows = 0 Then Return
            Dim Sheet As Worksheet = Me.Workbook.Worksheets.Item(sheetName)
            If Sheet.Type <> ExcelSheetType.NormalWorksheet Then Throw New ArgumentException("Specified worksheet is not a data worksheet")
            ValidateStructuralReferenceCompatibility(Sheet, rowIndex, shiftsRows:=True)
            Sheet.InsertRow(rowIndex + 1, rows)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AddCells(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer, shiftDirection As CellInsertShiftDirection, updateFormulasAndReferences As Boolean)
            Me.ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If rows < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rows), "Row number must be a positive value or zero")
            If columns < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columns), "Column number must be a positive value or zero")
            If rows = 0 OrElse columns = 0 Then Return
            Dim Sheet As Worksheet = Me.Workbook.Worksheets.Item(sheetName)
            If Sheet.Type <> ExcelSheetType.NormalWorksheet Then Throw New ArgumentException("Specified worksheet is not a data worksheet")
            Dim shiftsRows = shiftDirection = CellInsertShiftDirection.ShiftCellsDown
            ValidateStructuralReferenceCompatibility(Sheet, If(shiftsRows, rowIndex, columnIndex), shiftsRows,
                                                     If(shiftsRows, columnIndex, rowIndex), If(shiftsRows, columns, rows))
            Sheet.InsertRange(rowIndex + 1, columnIndex + 1, rows, columns, If(shiftsRows, InsertMoveOption.MoveDown, InsertMoveOption.MoveRight), InsertOptionsType.FormatDefault)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RemoveColumns(sheetName As String, startColumnIndex As Integer, columns As Integer, updateFormulasAndReferences As Boolean)
            Me.ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If columns < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columns), "Column number must be a positive value or zero")
            If columns = 0 Then Return
            Dim Sheet As Worksheet = Me.Workbook.Worksheets.Item(sheetName)
            If Sheet.Type <> ExcelSheetType.NormalWorksheet Then Throw New ArgumentException("Specified worksheet is not a data worksheet")
            ValidateStructuralReferenceCompatibility(Sheet, startColumnIndex, shiftsRows:=False)
            Try
                Sheet.DeleteColumn(startColumnIndex + 1, columns)
            Catch ex As Exception When ex.Message.IndexOf("Invalid Column name", StringComparison.OrdinalIgnoreCase) >= 0
                Throw New NotSupportedException(Me.EngineName & " doesn't support column removal for this workbook structure (usual failure reasons: print titles, named ranges)", ex)
            End Try
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RemoveCells(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer, shiftDirection As CellRemoveShiftDirection, updateFormulasAndReferences As Boolean)
            Me.ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If rows < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rows), "Row number must be a positive value or zero")
            If columns < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columns), "Column number must be a positive value or zero")
            If rows = 0 OrElse columns = 0 Then Return
            Dim Sheet As Worksheet = Me.Workbook.Worksheets.Item(sheetName)
            If Sheet.Type <> ExcelSheetType.NormalWorksheet Then Throw New ArgumentException("Specified worksheet is not a data worksheet")
            Dim toRowIndex As Integer = rowIndex + rows - 1
            Dim toColumnIndex As Integer = columnIndex + columns - 1
            Dim shiftsRows = shiftDirection = CellRemoveShiftDirection.ShiftCellsUp
            ValidateStructuralReferenceCompatibility(Sheet, If(shiftsRows, rowIndex, columnIndex), shiftsRows,
                                                     If(shiftsRows, columnIndex, rowIndex), If(shiftsRows, columns, rows))
            Sheet.DeleteRange(Sheet.Range(rowIndex + 1, columnIndex + 1, toRowIndex + 1, toColumnIndex + 1), If(shiftsRows, DeleteOption.MoveUp, DeleteOption.MoveLeft))
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub ClearCells(sheetName As String, rangeFirstCell As ExcelCell, rangeLastCell As ExcelCell)
            If rangeFirstCell.SheetName <> rangeLastCell.SheetName Then Throw New ArgumentException("Cells must be member of the same worksheet")
            If sheetName <> Nothing Then
                rangeFirstCell = rangeFirstCell.Clone
                rangeLastCell = rangeLastCell.Clone
                rangeFirstCell.SheetName = sheetName
                rangeLastCell.SheetName = sheetName
            End If
            If rangeFirstCell.SheetName = Nothing Then Throw New ArgumentNullException(NameOf(rangeFirstCell))
            Dim ws = Me.Workbook.Worksheets.Item(rangeFirstCell.SheetName)
            ws.Range(rangeFirstCell.Address & ":" & rangeLastCell.Address).ClearAll()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function IsEmptyCell(sheetName As String, ByVal rowIndex As Integer, ByVal columnIndex As Integer) As Boolean
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim Sheet = Me.Workbook.Worksheets.Item(sheetName)
            Return IsEmptyCell(Sheet, rowIndex, columnIndex)
        End Function

#Disable Warning CA1822 ' Member als statisch markieren
        ''' <summary>
        ''' Determines whether a cell contains empty content (cells with formulas are always considered as filled cells).
        ''' </summary>
        ''' <param name="sheet"></param>
        ''' <param name="rowIndex">Zero-based index</param>
        ''' <param name="columnIndex">Zero-based index</param>
        Private Overloads Function IsEmptyCell(ByVal sheet As Worksheet, ByVal rowIndex As Integer, ByVal columnIndex As Integer) As Boolean
#Enable Warning CA1822 ' Member als statisch markieren
            If sheet.Range(rowIndex + 1, columnIndex + 1).Formula <> Nothing Then
                Return False
            End If
            Dim value As Object = sheet.Range(rowIndex + 1, columnIndex + 1).Value
            If value Is Nothing Then
                Return True
            ElseIf value.GetType Is GetType(String) AndAlso CType(value, String) = Nothing Then
                Return True
            Else
                Return False
            End If
        End Function

        ''' <inheritdoc/>
        ''' <remarks></remarks>
        Public Overrides Function LookupCellFormattedText(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Try
                Dim CurrentCell = Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1)
                If CurrentCell.HasFormulaErrorValue Then
                    Return CurrentCell.FormulaErrorValue
                ElseIf CurrentCell.HasError Then
                    Return CurrentCell.ErrorValue
                ElseIf CurrentCell.HasFormula Then
                    Return CType(CurrentCell.DisplayedText, String)
                ElseIf CurrentCell.HasBoolean Then
                    Return CType(CurrentCell.BooleanValue, String)
                ElseIf CurrentCell.IsBlank Then
                    Return Nothing
                Else
                    'Dim CellValue As Object = CurrentCell.Value2
                    'If CellValue IsNot Nothing AndAlso CellValue.GetType() Is GetType(Boolean) AndAlso CurrentCell.Style.NumberFormat = "General" Then
                    '    Return Me.LookupCellValue(Of String)(sheetName, rowIndex, columnIndex)
                    'Else
                    'End If
                    Return CurrentCell.DisplayedText
                End If
            Catch ex As InvalidCastException
                Throw
            Catch ex As Exception
                Return "#ERROR: " & ex.Message
            End Try
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub UnprotectSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets.Item(sheetName).Unprotect()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub ProtectSheet(sheetName As String, level As ProtectionLevel)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Select Case level
                Case ProtectionLevel.StandardWithInsertDeleteRows
                    Me.Workbook.Worksheets.Item(sheetName).Protect(Nothing, SheetProtectionType.All)
                Case ProtectionLevel.Standard
                    Me.Workbook.Worksheets.Item(sheetName).Protect(Nothing, SheetProtectionType.LockedCells Or SheetProtectionType.UnLockedCells)
                Case ProtectionLevel.SelectAndEditUnlockedCellsOnly
                    Me.Workbook.Worksheets.Item(sheetName).Protect(Nothing, SheetProtectionType.UnLockedCells)
                Case ProtectionLevel.SelectAndEditAllCellsButNoFurtherEditing
                    Me.Workbook.Worksheets.Item(sheetName).Protect(Nothing, SheetProtectionType.LockedCells Or SheetProtectionType.UnLockedCells)
                Case ProtectionLevel.SelectNoCellsAndNoEditing
                    Me.Workbook.Worksheets.Item(sheetName).Protect(Nothing, SheetProtectionType.None)
                Case Else
                    Throw New NotImplementedException
            End Select
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub RecalculateAllInternal()
            'Throw New NotSupportedException("Epplus can't successfully calculate all formulas")
            If Me.CalculationModuleDisabled Then Throw New InvalidOperationException("Calculation engine is disabled, requested recalculation failed")
            Me.Workbook.CalculateAllValue()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Property AutoCalculationEnabledWorkbookSetting As Boolean
            Get
                If Me._Workbook IsNot Nothing Then
                    Return (Me.Workbook.CalculationMode = ExcelCalculationMode.Auto)
                Else
                    Return MyBase.AutoCalculationEnabledWorkbookSetting
                End If
            End Get
            Set(value As Boolean)
                MyBase.AutoCalculationEnabledWorkbookSetting = value
                If Me._Workbook IsNot Nothing Then
                    If value Then
                        Me.Workbook.CalculationMode = ExcelCalculationMode.Auto
                    Else
                        Me.Workbook.CalculationMode = ExcelCalculationMode.Manual
                    End If
                End If
            End Set
        End Property

        ''' <inheritdoc/>
        Public Overrides Function IsProtectedSheet(sheetName As String) As Boolean
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Return Me.Workbook.Worksheets.Item(sheetName).ProtectContents
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub RemoveSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            SyncLock WorkbookSaveLock
                If _emptyWorksheetPlaceholder IsNot Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName))
                Dim sheets = Me.Workbook.Worksheets
                If sheets.Count <> 1 OrElse Not String.Equals(sheets(0).Name, sheetName, StringComparison.OrdinalIgnoreCase) Then
                    sheets.Remove(sheetName)
                    Return
                End If

                ' Spire requires a physical worksheet. Keep an empty backing sheet until the next addition or save.
                Dim originalName = sheets(0).Name
                Dim placeholder = sheets.Add("_Empty_" & Guid.NewGuid().ToString("N").Substring(0, 24))
                Try
                    sheets.Remove(originalName)
                Catch
                    sheets.Remove(placeholder.Name)
                    Throw
                End Try
                _emptyWorksheetPlaceholder = placeholder
            End SyncLock
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AddSheet(sheetName As String, beforeSheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            SyncLock WorkbookSaveLock
                If _emptyWorksheetPlaceholder IsNot Nothing Then
                    If beforeSheetName <> Nothing Then Throw New ArgumentOutOfRangeException(NameOf(beforeSheetName))
                    _emptyWorksheetPlaceholder.Name = sheetName
                    _emptyWorksheetPlaceholder.Select()
                    _emptyWorksheetPlaceholder = Nothing
                    Return
                End If

                Me.Workbook.Worksheets.Add(sheetName)
                If beforeSheetName <> Nothing Then
                    Dim OldIndex As Integer = Me.Workbook.Worksheets(sheetName).Index
                    Dim NewIndex As Integer = Me.Workbook.Worksheets(beforeSheetName).Index
                    Me.Workbook.Worksheets.Move(OldIndex, NewIndex)
                End If
            End SyncLock
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function SelectedSheetName() As String
            If _emptyWorksheetPlaceholder IsNot Nothing Then Return Nothing
            Return Me.Workbook.ActiveSheet.Name
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub SelectSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets.Item(sheetName).Select()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub SelectSheet(sheetIndex As Integer)
            Me.SelectSheet(Me.SheetNames(sheetIndex))
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub CloseExcelAppInstance()
            Me.Close()
            'No external excel engine application to close
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub UnhideSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets.Item(sheetName).Visibility = WorksheetVisibility.Visible
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub HideSheet(sheetName As String, stronglyHide As Boolean)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If stronglyHide Then
                Me.Workbook.Worksheets.Item(sheetName).Visibility = WorksheetVisibility.StrongHidden
            Else
                Me.Workbook.Worksheets.Item(sheetName).Visibility = WorksheetVisibility.Hidden
            End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function IsHiddenSheet(sheetName As String) As Boolean
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Return Me.Workbook.Worksheets.Item(sheetName).Visibility <> WorksheetVisibility.Visible
        End Function

        ''' <summary>
        ''' Writes a data table to a worksheet and replaces existing worksheet content.
        ''' </summary>
        ''' <param name="dataTable">Data table to write.</param>
        ''' <param name="sheetName">Worksheet name.</param>
        Public Sub WriteTableToSheet(dataTable As DataTable, sheetName As String)

            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim WorkSheet = Me.Workbook.Worksheets.Item(sheetName)
            WorkSheet.Clear()

            'Paste the column headers
            For ColCounter As Integer = 0 To dataTable.Columns.Count - 1
                Dim headline As String = dataTable.Columns(ColCounter).ColumnName
                WorkSheet.Range(1, ColCounter + 1).Value = headline
                WorkSheet.Range(1, ColCounter + 1).Style.Font.IsBold = True
                WorkSheet.Range(1, ColCounter + 1).Borders(BordersLineType.EdgeBottom).LineStyle = LineStyleType.Medium
                WorkSheet.Range(1, ColCounter + 1).Borders(BordersLineType.EdgeBottom).Color = System.Drawing.Color.FromArgb(0, 0, 0)
            Next

            'Fehlerwert Rückgabe von FEHLER.TYP 
            '#NULL! 1 
            '#DIV/0! 2  --> NaN
            '#VALUE! 3 
            '#REF! 4 
            '#NAME? 5
            '#NUM! 6   --> Infinity (Positive/Negative)
            '#NA 7      
            'Sonstiges #NA 
            '{blank}    --> DBNull

            'Paste the data from the datatable
            For RowCounter As Integer = 0 To dataTable.Rows.Count - 1
                For ColCounter As Integer = 0 To dataTable.Columns.Count - 1
                    Dim value As Object = dataTable.Rows(RowCounter)(ColCounter)
                    If IsDBNull(value) Then
                        WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value = Nothing
                    ElseIf value.GetType Is GetType(String) Then
                        'Excel requires line-breaks to be an LF character only, not a windows typical CR+LF
                        If CType(value, String) <> Nothing Then
                            value = Replace(CType(value, String), ControlChars.CrLf, ControlChars.Lf) 'Windows line breaks
                            value = Replace(CType(value, String), ControlChars.Cr, ControlChars.Lf) 'Mac or Linux line break
                        End If
                        WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Formula = ""
                        WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value = CType(value, String)
                    ElseIf value.GetType Is GetType(DateTime) Then
                        Dim datevalue As DateTime = CType(value, DateTime)
                        Try
                            'Re-create datevalue to strip off any other additional properties
                            datevalue = New DateTime(datevalue.Year, datevalue.Month, datevalue.Day, datevalue.Hour, datevalue.Minute, datevalue.Second, datevalue.Millisecond)
                            'Write back the new cell value
                            If datevalue = New DateTime Then
                                WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = Nothing
                            Else
                                'WorkSheet.Workbook.DateTimeToNumber(datevalue)
                                WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = datevalue
                                If dataTable.Columns(ColCounter).ExtendedProperties.ContainsKey("Format") Then
                                    WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Style.NumberFormat = CType(dataTable.Columns(ColCounter).ExtendedProperties("Format"), String)
                                Else
                                    WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Style.NumberFormat = "yyyy-MM-dd HH:mm:ss"
                                End If
                            End If
                        Catch ex As Exception
                            Throw New InvalidOperationException("Error writing a date/time value """ & datevalue.ToString(System.Globalization.CultureInfo.InvariantCulture) & """ in row " & (RowCounter + 1), ex)
                        End Try
                    ElseIf value.GetType Is GetType(Decimal) Then
                        Dim decimalValue As Decimal = CType(value, Decimal)
                        WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = decimalValue
                    ElseIf value.GetType Is GetType(Double) Then
                        Dim doubleValue As Double = CType(value, Double)
                        If doubleValue = Double.PositiveInfinity Then
                            WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = value 'OfficeOpenXml.ExcelErrorValue.Values.Num
                        ElseIf doubleValue = Double.NegativeInfinity Then
                            WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = value 'OfficeOpenXml.ExcelErrorValue.Values.Num
                        ElseIf Double.IsNaN(doubleValue) Then
                            WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = value 'OfficeOpenXml.ExcelErrorValue.Values.Div0
                        ElseIf Double.Epsilon = doubleValue Then
                            'too small number would be rounded to just 0
                            WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = value 'OfficeOpenXml.ExcelErrorValue.Values.Num
                        Else
                            WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = CType(value, Double)
                        End If
                    ElseIf value.GetType Is GetType(Int16) OrElse value.GetType Is GetType(Int32) Then
                        WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = CType(value, Int32)
                    ElseIf value.GetType Is GetType(Int64) Then
                        WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = CType(value, Double)
                    ElseIf value.GetType Is GetType(Boolean) Then
                        WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value2 = CType(value, Boolean)
                    Else
                        WorkSheet.Range(RowCounter + 1 + 1, ColCounter + 1).Value = CType(value, Object).ToString
                    End If
                Next
            Next

            ' Auto size all worksheet columns which contain data
            For MyCounter As Integer = 0 To WorkSheet.LastColumn - 1
                WorkSheet.AutoFitColumn(MyCounter)
            Next

            WorkSheet.TabColor = System.Drawing.Color.Black
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function LookupCellErrorValue(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.Workbook.Worksheets(sheetName).Range(rowIndex + 1, columnIndex + 1).HasFormulaErrorValue Then
                Return Me.Workbook.Worksheets(sheetName).Range(rowIndex + 1, columnIndex + 1).FormulaErrorValue
            ElseIf Me.Workbook.Worksheets(sheetName).Range(rowIndex + 1, columnIndex + 1).HasError Then
                Return Me.Workbook.Worksheets(sheetName).Range(rowIndex + 1, columnIndex + 1).ErrorValue
            Else
                Return Nothing
            End If
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub ClearSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets.Item(sheetName).Clear()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub SelectCell(cell As ExcelCell)
            If cell.SheetName = Nothing Then Throw New ArgumentException("Sheet name required", NameOf(cell))
            Dim WorkSheet As Worksheet = Me.Workbook.Worksheets.Item(cell.SheetName)
            WorkSheet.Range(cell.Address(False)).Activate(True)
        End Sub

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property HasVbaProject As Boolean
            Get
                Return Me.Workbook.HasMacros
            End Get
        End Property

        ''' <inheritdoc/>
        Public Overrides Sub RemoveVbaProject()
            If Me.Workbook.HasMacros = False Then Return 'Shortcut and circumvent following workaround

            'NOTE: Manufacturer component doesn't provide a direct way to remove the VBA project (setting Me.Workbook.HasMacros = False has no effect)
            'NOTE: VBA project will be removed automatically when saving as non-xlsm-file            

            '0. Lookup required private field of Spire.Xls
            Dim XlsWorkbookMembers = CompuMaster.Reflection.NonPublicInstanceMembers.GetMembers(Of System.Reflection.FieldInfo)(Me.Workbook.GetType, GetType(Spire.Xls.Core.Spreadsheet.XlsWorkbook))
            If XlsWorkbookMembers.Count <> 1 Then
                Throw New NotSupportedException("Spire.Xls incompatibility, please open an issue at https://github.com/CompuMasterGmbH/CompuMaster.Excel")
            End If

            '0. Preserve required values for later reset
            Dim XlsWb = CompuMaster.Reflection.NonPublicInstanceMembers.InvokeFieldGet(Of Spire.Xls.Core.Spreadsheet.XlsWorkbook)(Me.Workbook, Me.Workbook.GetType, XlsWorkbookMembers(0).Name)
            Dim PreservedFileName As String = XlsWb.FullFileName
            Dim PreservedIsSavedState As Boolean = Me.Workbook.IsSaved

            '1. Save to temp file
            Dim TempFile As String = System.IO.Path.GetTempPath() + Guid.NewGuid().ToString() + ".xlsx"
            Me.Workbook.SaveToFile(TempFile)

            '2. Reload
            Me.Workbook.LoadFromFile(TempFile)

            '3. Reset FileName property
            Me.SetWorkbookFilePath(PreservedFileName)

            '4. Reset IsSaved property
            Me.Workbook.IsSaved = PreservedIsSavedState
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Function MergedCells(sheetName As String) As List(Of ExcelOps.ExcelRange)
            Dim Result As New List(Of ExcelOps.ExcelRange)
            Dim Sheet = Me.Workbook.Worksheets.Item(sheetName)
            Dim AllMergedCells As CellRange()
            Try
                AllMergedCells = Sheet.MergedCells
            Catch ex As NullReferenceException
                AllMergedCells = Array.Empty(Of CellRange)()
            End Try
            For MyCounter As Integer = 0 To AllMergedCells.Length - 1
                Result.Add(New ExcelRange(sheetName, AllMergedCells(MyCounter).RangeAddressLocal))
            Next
            Return Result
        End Function

        ''' <inheritdoc/>
        Public Overrides Function IsMergedCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            Return Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).HasMerged
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub UnMergeCells(sheetName As String, rowIndex As Integer, columnIndex As Integer)
            Me.Workbook.Worksheets.Item(sheetName).Range(rowIndex + 1, columnIndex + 1).MergeArea.UnMerge()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub MergeCells(sheetName As String, fromRowIndex As Integer, fromColumnIndex As Integer, toRowIndex As Integer, toColumnIndex As Integer)
            Me.Workbook.Worksheets.Item(sheetName).Range(fromRowIndex + 1, fromColumnIndex + 1, toRowIndex + 1, toColumnIndex + 1).Merge(True)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String)
            Dim LastColumnIndex = Me.LookupLastColumnIndex(sheetName)
            For ColumnIndex As Integer = 0 To LastColumnIndex
                Me.AutoFitColumns(sheetName, ColumnIndex)
            Next
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String, minimumWidth As Double)
            Dim LastColumnIndex = Me.LookupLastColumnIndex(sheetName)
            For ColumnIndex As Integer = 0 To LastColumnIndex
                Me.AutoFitColumns(sheetName, ColumnIndex, minimumWidth)
            Next
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String, columnIndex As Integer)
            Me.Workbook.Worksheets.Item(sheetName).AutoFitColumn(columnIndex + 1) 'NOTE: AutoFitColumn's argument "columnIndex" seems to be 1-based
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String, columnIndex As Integer, minimumWidth As Double)
            Me.AutoFitColumns(sheetName, columnIndex)
            If Me.Workbook.Worksheets.Item(sheetName).Columns(columnIndex).ColumnWidth < minimumWidth Then
                Me.Workbook.Worksheets.Item(sheetName).Columns(columnIndex).ColumnWidth = minimumWidth
            End If
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Uses the Spire XLS PDF renderer and the edition's conversion limits.</remarks>
        Public Overrides Sub ExportWorkbookToPdf(filePath As String, Optional fromPageIndex As Integer? = Nothing,
                                                 Optional toPageIndex As Integer? = Nothing, Optional ignorePrintAreas As Boolean = False)
            ExportSpirePdf(Nothing, filePath, fromPageIndex, toPageIndex, ignorePrintAreas)
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Supports worksheets for single-sheet PDF export.</remarks>
        Public Overrides Sub ExportSheetToPdf(sheetName As String, filePath As String, Optional fromPageIndex As Integer? = Nothing,
                                              Optional toPageIndex As Integer? = Nothing, Optional ignorePrintAreas As Boolean = False)
            ExportSpirePdf(FindSpirePrintWorksheet(sheetName), filePath, fromPageIndex, toPageIndex, ignorePrintAreas)
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Prints the Spire-rendered document through a Windows printer driver.</remarks>
        Public Overrides Sub PrintWorkbook(Optional printerName As String = Nothing, Optional copies As Integer = 1,
                                           Optional fromPageIndex As Integer? = Nothing, Optional toPageIndex As Integer? = Nothing,
                                           Optional ignorePrintAreas As Boolean = False, Optional printToFilePath As String = Nothing)
            PrintSpirePdf(Nothing, printerName, copies, fromPageIndex, toPageIndex, ignorePrintAreas, printToFilePath)
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Supports worksheets and uses the Spire PDF renderer and a Windows printer driver.</remarks>
        Public Overrides Sub PrintSheet(sheetName As String, Optional printerName As String = Nothing, Optional copies As Integer = 1,
                                        Optional fromPageIndex As Integer? = Nothing, Optional toPageIndex As Integer? = Nothing,
                                        Optional ignorePrintAreas As Boolean = False, Optional printToFilePath As String = Nothing)
            PrintSpirePdf(FindSpirePrintWorksheet(sheetName), printerName, copies, fromPageIndex, toPageIndex, ignorePrintAreas, printToFilePath)
        End Sub

        Private Function FindSpirePrintWorksheet(sheetName As String) As Worksheet
            If String.IsNullOrWhiteSpace(sheetName) Then Throw New ArgumentException("Specify a worksheet name.", NameOf(sheetName))
            For Each sheet As Worksheet In Workbook.Worksheets
                If String.Equals(sheet.Name, sheetName, StringComparison.OrdinalIgnoreCase) Then Return sheet
            Next
            If ChartSheetNames().Any(Function(name) String.Equals(name, sheetName, StringComparison.OrdinalIgnoreCase)) Then
                Throw New NotSupportedException(EngineName & " does not export or print an individual chart sheet through this operation.")
            End If
            Throw New ArgumentException("Worksheet not found: " & sheetName, NameOf(sheetName))
        End Function

        Private Sub ExportSpirePdf(worksheet As Worksheet, filePath As String, fromPageIndex As Integer?, toPageIndex As Integer?, ignorePrintAreas As Boolean)
            If String.IsNullOrWhiteSpace(filePath) Then Throw New ArgumentException("Specify an output file path.", NameOf(filePath))
            Dim destination = Path.GetFullPath(filePath)
            ValidateSpirePrintPages(fromPageIndex, toPageIndex)
            Using output As New MemoryStream()
                RenderSpirePdf(output, worksheet, ignorePrintAreas)
                If fromPageIndex.HasValue OrElse toPageIndex.HasValue Then
                    Using document As New Spire.Pdf.PdfDocument(output), selection As New Spire.Pdf.PdfDocument()
                        Dim pages = ResolveSpirePrintPages(document.Pages.Count, fromPageIndex, toPageIndex)
                        selection.InsertPageRange(document, pages.First, pages.Last)
                        selection.SaveToFile(destination, Spire.Pdf.FileFormat.PDF)
                    End Using
                Else
                    Using destinationStream = File.Create(destination)
                        output.CopyTo(destinationStream)
                    End Using
                End If
            End Using
        End Sub

        Private Sub PrintSpirePdf(worksheet As Worksheet, printerName As String, copies As Integer,
                                  fromPageIndex As Integer?, toPageIndex As Integer?, ignorePrintAreas As Boolean, printToFilePath As String)
            If Not RuntimeInformation.IsOSPlatform(OSPlatform.Windows) Then
                Throw New PlatformNotSupportedException(EngineName & " requires a Windows printer driver for printing.")
            End If
            If copies < 1 OrElse copies > Short.MaxValue Then Throw New ArgumentOutOfRangeException(NameOf(copies))
            If printerName IsNot Nothing AndAlso String.IsNullOrWhiteSpace(printerName) Then
                Throw New ArgumentException("Specify a printer name or omit it to use the default printer.", NameOf(printerName))
            End If
            If printToFilePath IsNot Nothing AndAlso String.IsNullOrWhiteSpace(printToFilePath) Then
                Throw New ArgumentException("Specify an output file path.", NameOf(printToFilePath))
            End If
            ValidateSpirePrintPages(fromPageIndex, toPageIndex)
            Using output As New MemoryStream()
                RenderSpirePdf(output, worksheet, ignorePrintAreas)
                Using document As New Spire.Pdf.PdfDocument(output)
                    Dim settings = document.PrintSettings
                    settings.PrintController = New System.Drawing.Printing.StandardPrintController()
                    settings.Copies = CShort(copies)
                    If printerName IsNot Nothing Then
                        Dim printer As New System.Drawing.Printing.PrinterSettings With {.PrinterName = printerName}
                        If Not printer.IsValid Then Throw New ArgumentException("Printer not found: " & printerName, NameOf(printerName))
                        settings.PrinterName = printerName
                    End If
                    If fromPageIndex.HasValue OrElse toPageIndex.HasValue Then
                        Dim pages = ResolveSpirePrintPages(document.Pages.Count, fromPageIndex, toPageIndex)
                        settings.SelectSomePages(Enumerable.Range(pages.First + 1, pages.Last - pages.First + 1).ToArray())
                    End If
                    If printToFilePath IsNot Nothing Then settings.PrintToFile(Path.GetFullPath(printToFilePath))
                    document.Print()
                End Using
            End Using
        End Sub

        Private Sub RenderSpirePdf(output As Stream, worksheet As Worksheet, ignorePrintAreas As Boolean)
            SyncLock WorkbookSaveLock
                Dim activeSheetIndex = Workbook.ActiveSheetIndex
                Dim selectedTab = Workbook.SelectedTab
                Dim changedAreas As New List(Of (Setting As PageSetup, Area As String))
                If ignorePrintAreas Then
                    Dim worksheets = If(worksheet Is Nothing, Workbook.Worksheets.Cast(Of Worksheet)(), {worksheet})
                    For Each sheet In worksheets
                        Dim setting = sheet.PageSetup
                        If Not String.IsNullOrEmpty(setting.PrintArea) Then changedAreas.Add((setting, setting.PrintArea))
                    Next
                End If
                Try
                    For Each item In changedAreas
                        item.Setting.PrintArea = String.Empty
                    Next
                    If worksheet Is Nothing Then
                        Workbook.SaveToStream(output, FileFormat.PDF)
                    Else
                        worksheet.SaveToPdfStream(output)
                    End If
                Finally
                    For Each item In changedAreas
                        item.Setting.PrintArea = item.Area
                    Next
                    If Workbook.SelectedTab <> selectedTab Then Workbook.SelectedTab = selectedTab
                    If Workbook.ActiveSheetIndex <> activeSheetIndex Then Workbook.ActiveSheetIndex = activeSheetIndex
                End Try
            End SyncLock
            output.Position = 0
        End Sub

        Private Shared Sub ValidateSpirePrintPages(fromPageIndex As Integer?, toPageIndex As Integer?)
            If fromPageIndex.GetValueOrDefault() < 0 Then Throw New ArgumentOutOfRangeException(NameOf(fromPageIndex))
            If toPageIndex.GetValueOrDefault() < 0 Then Throw New ArgumentOutOfRangeException(NameOf(toPageIndex))
            If fromPageIndex.HasValue AndAlso toPageIndex.HasValue AndAlso fromPageIndex.Value > toPageIndex.Value Then
                Throw New ArgumentException("The last page must follow or equal the first page.", NameOf(toPageIndex))
            End If
        End Sub

        Private Shared Function ResolveSpirePrintPages(pageCount As Integer, fromPageIndex As Integer?, toPageIndex As Integer?) As (First As Integer, Last As Integer)
            Dim first = fromPageIndex.GetValueOrDefault()
            If first >= pageCount Then Throw New ArgumentOutOfRangeException(NameOf(fromPageIndex), "The first page is outside the rendered document.")
            Dim last = Math.Min(toPageIndex.GetValueOrDefault(pageCount - 1), pageCount - 1)
            Return (first, last)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function ExportChartSheetImage(chartSheetName As String) As Image
            Dim ChartSheet = Me.Workbook.GetChartSheetByName(chartSheetName)
            Return Workbook.SaveChartAsImage(ChartSheet)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function ExportChartImage(workSheetName As String) As System.Drawing.Image()
            Dim WorkSheet = Me.Workbook.Worksheets(workSheetName)
            Return Workbook.SaveChartAsImage(WorkSheet)
        End Function

    End Class

End Namespace
