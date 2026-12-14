Option Strict On
Option Explicit On

'NOTE:    THIS FILE IS UPDATED IN DIRECTORY ExcelOps-EpplusFreeFixCalcsEdition FIRST AND COPIED TO ExcelOps-EpplusPolyform AFTERWARDS
'SEE:     clone-build-files.cmd/.sh/.ps1
'WARNING: PLEASE CHANGE THIS FILE ONLY AT REQUIRED LOCATION, OR CHANGES WILL BE LOST!

Imports System.ComponentModel
Imports System.Data
Imports System.IO
Imports System.Net
Imports System.Text
Imports CompuMaster.Epplus4
Imports CompuMaster.Epplus4.FormulaParsing
Imports CompuMaster.Epplus4.FormulaParsing.Logging

Namespace ExcelOps

    Partial Public Class EpplusFreeExcelDataOperations
        Inherits ExcelDataOperationsBase

        ''' <inheritdoc/>
        Protected Overrides Function GetCustomPropertyNamesCore() As IReadOnlyList(Of String)
            Return New XlsxCustomProperties(Workbook.Properties.CustomPropertiesXml).Names()
        End Function

        ''' <inheritdoc/>
        Protected Overrides Function GetCustomPropertyValueCore(name As String) As Object
            Return New XlsxCustomProperties(Workbook.Properties.CustomPropertiesXml).GetValue(name)
        End Function

        ''' <inheritdoc/>
        Protected Overrides Sub SetCustomPropertyValueCore(name As String, value As String)
            Dim properties As New XlsxCustomProperties(Workbook.Properties.CustomPropertiesXml)
            properties.SetValue(name, value)
        End Sub

        Private _discardSavedChartCaches As Boolean

        ''' <inheritdoc/>
        Public Overrides Sub Close()
            If Me.IsClosed = False Then Me._WorkbookPackage.Dispose()
            Me._WorkbookPackage = Nothing
        End Sub

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property IsClosed As Boolean
            Get
                Return Me._WorkbookPackage Is Nothing
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides Sub SaveInternal(cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            Me.SaveAsInternal(Me.FilePath, cachedCalculationsOption)
            'FOLLOWING CODE MIGHT END UP IN EXCEPTION BECAUSE OF Epplus4 BUGS, THEREFORE SAVEAS IS USED INSTEAD OF SAVE
            'If Me.PasswordForOpening <> Nothing Then
            '    Me.WorkbookPackage.Save(Me.PasswordForOpening)
            'Else
            '    Me.WorkbookPackage.Save()
            'End If
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub SaveInternal_ApplyCachedCalculationOption(cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            If cachedCalculationsOption = SaveOptionsForDisabledCalculationEngines.DefaultBehaviour Then
                cachedCalculationsOption = SaveOptionsForDisabledCalculationEngines.NoReset
            End If
            Select Case cachedCalculationsOption
                Case SaveOptionsForDisabledCalculationEngines.AlwaysResetCalculatedValuesForForcedCellRecalculation
                    Me.ResetCellValueFromFormulaCellInWholeWorkbook()
                Case SaveOptionsForDisabledCalculationEngines.ResetCalculatedValuesForForcedCellRecalculationIfRecalculationRequired
                    If Me.RecalculationRequired Then Me.ResetCellValueFromFormulaCellInWholeWorkbook()
                Case SaveOptionsForDisabledCalculationEngines.NoReset
                    'do nothing
                Case Else
                    Throw New NotImplementedException("Invalid option: " & cachedCalculationsOption)
            End Select
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub PrepareVbaForSave(destination As String)
            Select Case Path.GetExtension(destination)?.ToLowerInvariant()
                Case ".xlsx", ".xltx", ".xlsm", ".xltm"
                    MyBase.PrepareVbaForSave(destination)
                Case Else
                    Throw New NotSupportedException(EngineName & " workbook save does not support the destination extension '" & Path.GetExtension(destination) & "'.")
            End Select
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub SaveAsInternal(fileName As String, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            Dim destination As New FileInfo(fileName)
            EnsureVisibleSheetForSave()
            SavePackage(destination)

            ' Reload the package so it can be saved again by the engine.
            Me._FilePath = destination.FullName
            Me.ReloadFromFile()
            _discardSavedChartCaches = False
        End Sub

        Private Sub SaveStagedPackage(destination As FileInfo, Optional adjustFormat As Action(Of Stream) = Nothing)
            Dim encryption = WorkbookPackage.Encryption
            Dim password = If(Not String.IsNullOrEmpty(PasswordForOpening), PasswordForOpening, If(encryption.IsEncrypted, encryption.Password, Nothing))
            Dim temporaryPath = Path.Combine(destination.DirectoryName, Path.GetRandomFileName())
            Dim output As New FileStream(temporaryPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None)
            Try
                Using output
                    If password Is Nothing Then
                        SavePackageStream(destination, output)
                        FinalizePackage(output, adjustFormat)
                    Else
                        ' Keep the decrypted workbook in memory when the destination is encrypted.
                        Using packageStream As New MemoryStream()
                            Dim originalPassword = encryption.Password
                            encryption.IsEncrypted = False
                            Try
                                SavePackageStream(destination, packageStream)
                            Finally
                                encryption.Password = originalPassword
                            End Try
                            FinalizePackage(packageStream, adjustFormat)
                            WriteEncryptedPackage(destination, packageStream, output, password)
                        End Using
                    End If
                End Using
                If destination.Exists Then
                    File.Replace(temporaryPath, destination.FullName, Nothing)
                Else
                    File.Move(temporaryPath, destination.FullName)
                End If
            Finally
                File.Delete(temporaryPath)
            End Try
        End Sub

        Private Sub FinalizePackage(packageStream As Stream, adjustFormat As Action(Of Stream))
            If _discardSavedChartCaches Then WorkbookChartCacheReset.ClearSerializedCalculationCaches(packageStream)
            packageStream.Position = 0
            If adjustFormat IsNot Nothing Then
                adjustFormat(packageStream)
                packageStream.Position = 0
            End If
        End Sub

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property WorkbookFilePath As String
            Get
                If Me.IsClosed Then
                    Return Nothing
                Else
                    Return Me.WorkbookPackage.File?.FullName
                End If
            End Get
        End Property

        ''' <inheritdoc/>
        Public Overrides Function SheetNames() As List(Of String)
            Dim Result As New List(Of String)
            For Each ws As ExcelWorksheet In Me.Workbook.Worksheets
                Result.Add(ws.Name)
            Next
            Return Result
        End Function

        ''' <inheritdoc/>
        Public Overrides Function WorkSheetNames() As List(Of String)
            Dim Result As New List(Of String)
            For Each ws As ExcelWorksheet In Me.Workbook.Worksheets
                If ws.GetType IsNot GetType(ExcelChartsheet) Then
                    Result.Add(ws.Name)
                End If
            Next
            Return Result
        End Function

        ''' <inheritdoc/>
        Public Overrides Function ChartSheetNames() As List(Of String)
            Dim Result As New List(Of String)
            For Each ws As ExcelWorksheet In Me.Workbook.Worksheets
                If ws.GetType Is GetType(ExcelChartsheet) Then
                    Result.Add(ws.Name)
                End If
            Next
            Return Result
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub CleanupRangeNames()
            Dim NamesToRemove As New List(Of String)
            For Each namedRange In Me.Workbook.Names
                NamesToRemove.Add(namedRange.Name)
            Next
            For Each Name As String In NamesToRemove
                Me.Workbook.Names.Remove(Name)
            Next

            For Each worksheet In Me.Workbook.Worksheets
                Dim NamesInWorksheetToRemove As New List(Of String)
                For Each namedRange In worksheet.Names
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
            Dim MyExcelCellAddress As ExcelCellAddress = New ExcelAddress(cell.Address).Start
            If Me.IsMissingCalculatedCellValueFromFormulaCell(cell) Then Throw New MissingCalculatedCellValueException(Me.FilePath, cell, Me.LookupCellFormula(cell))
            Try
                Select Case GetType(T)
                    Case GetType(Integer), GetType(Long), GetType(Byte), GetType(Double), GetType(Decimal), GetType(Boolean)
                        If Trim(Me.Workbook.Worksheets(cell.SheetName).GetValue(Of String)(MyExcelCellAddress.Row, MyExcelCellAddress.Column)) = Nothing Then
                            Return Nothing
                        Else
                            Return Me.Workbook.Worksheets(cell.SheetName).GetValue(Of T)(MyExcelCellAddress.Row, MyExcelCellAddress.Column)
                        End If
                    Case GetType(String)
                        Try
                            Return Me.Workbook.Worksheets(cell.SheetName).GetValue(Of T)(MyExcelCellAddress.Row, MyExcelCellAddress.Column)
                        Catch ex As InvalidCastException
                            Dim CellValue As Object = Me.Workbook.Worksheets(cell.SheetName).GetValue(MyExcelCellAddress.Row, MyExcelCellAddress.Column)
                            If CellValue.GetType Is GetType(CompuMaster.Epplus4.ExcelErrorValue) Then
                                Dim ErrorValue As String = CType(CellValue, CompuMaster.Epplus4.ExcelErrorValue).ToString
                                Return CType(CType(ErrorValue, Object), T)
                            Else
                                Throw
                            End If
                        End Try
                    Case GetType(Object)
                        Return CType(Me.Workbook.Worksheets(cell.SheetName).GetValue(MyExcelCellAddress.Row, MyExcelCellAddress.Column), T)
                    Case Else
                        Return Me.Workbook.Worksheets(cell.SheetName).GetValue(Of T)(MyExcelCellAddress.Row, MyExcelCellAddress.Column)
                End Select
            Catch ex As InvalidCastException
                Throw New System.FormatException("Value """ & Me.LookupCellFormattedText(cell) & """ in cell """ & cell.Address(True) & """ can't be converted to " & GetType(T).Name, ex)
            Catch ex As FormatException
                Throw New System.FormatException("Value """ & Me.LookupCellFormattedText(cell) & """ in cell """ & cell.Address(True) & """ can't be converted to " & GetType(T).Name, ex)
            End Try
        End Function

        '''' <summary>
        '''' Read a cell value
        '''' </summary>
        '''' <typeparam name="T"></typeparam>
        '''' <param name="cell"></param>
        '''' <returns></returns>
        '''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        'Private Overloads Function LookupCellValue(Of T)(cell As EpplusFreeOfficeOpenXml.ExcelRange) As T
        '    Select Case GetType(T)
        '        Case GetType(Integer), GetType(Long), GetType(Byte), GetType(Double), GetType(Decimal), GetType(Boolean)
        '            If Trim(cell.GetValue(Of String)) = Nothing Then
        '                Return Nothing
        '            Else
        '                Return cell.GetValue(Of T)
        '            End If
        '        Case GetType(String)
        '            Try
        '                Return cell.GetValue(Of T)
        '            Catch ex As InvalidCastException
        '                Dim CellValue As Object = cell.Value
        '                If CellValue.GetType Is GetType(EpplusFreeOfficeOpenXml.ExcelErrorValue) Then
        '                    Dim ErrorValue As String = CType(CellValue, EpplusFreeOfficeOpenXml.ExcelErrorValue).ToString
        '                    Return CType(CType(ErrorValue, Object), T)
        '                Else
        '                    Throw
        '                End If
        '            End Try
        '        Case GetType(Object)
        '            Return CType(cell.Value, T)
        '        Case Else
        '            Return cell.GetValue(Of T)
        '    End Select
        'End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormat(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Return CompuMaster.Data.Utils.StringNotEmptyOrNothing(Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Style.Numberformat.Format)
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValue(Of T)(sheetName As String, rowIndex As Integer, columnIndex As Integer) As T
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.IsMissingCalculatedCellValueFromFormulaCell(sheetName, rowIndex, columnIndex) Then Throw New MissingCalculatedCellValueException(Me.FilePath, sheetName, rowIndex, columnIndex, Me.LookupCellFormula(sheetName, rowIndex, columnIndex))
            Try
                Select Case GetType(T)
                    Case GetType(Integer), GetType(Long), GetType(Byte), GetType(Double), GetType(Decimal), GetType(Boolean)
                        If Trim(Me.Workbook.Worksheets(sheetName).GetValue(Of String)(rowIndex + 1, columnIndex + 1)) = Nothing Then
                            Return Nothing
                        Else
                            Return Me.Workbook.Worksheets(sheetName).GetValue(Of T)(rowIndex + 1, columnIndex + 1)
                        End If
                    Case GetType(String)
                        Try
                            Return Me.Workbook.Worksheets(sheetName).GetValue(Of T)(rowIndex + 1, columnIndex + 1)
                        Catch ex As InvalidCastException
                            Dim CellValue As Object = Me.Workbook.Worksheets(sheetName).GetValue(rowIndex + 1, columnIndex + 1)
                            If CellValue.GetType Is GetType(CompuMaster.Epplus4.ExcelErrorValue) Then
                                Dim ErrorValue As String = CType(CellValue, CompuMaster.Epplus4.ExcelErrorValue).ToString
                                Return CType(CType(ErrorValue, Object), T)
                            Else
                                Throw
                            End If
                        End Try
                    Case GetType(Object)
                        Return CType(Me.Workbook.Worksheets(sheetName).GetValue(rowIndex + 1, columnIndex + 1), T)
                    Case Else
                        Return Me.Workbook.Worksheets(sheetName).GetValue(Of T)(rowIndex + 1, columnIndex + 1)
                End Select
            Catch ex As InvalidCastException
                Throw New System.FormatException("Value """ & Me.LookupCellFormattedText(sheetName, rowIndex, columnIndex) & """ in cell """ & New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All).Address(True) & """ can't be converted to " & GetType(T).Name, ex)
            Catch ex As FormatException
                Throw New System.FormatException("Value """ & Me.LookupCellFormattedText(sheetName, rowIndex, columnIndex) & """ in cell """ & New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All).Address(True) & """ can't be converted to " & GetType(T).Name, ex)
            End Try
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        Public Overrides Function TryLookupCellValue(Of T As Structure)(cell As ExcelCell) As T?
            Dim MyExcelCellAddress As ExcelCellAddress = New ExcelAddress(cell.Address).Start
            If Me.IsMissingCalculatedCellValueFromFormulaCell(cell) Then Throw New MissingCalculatedCellValueException(Me.FilePath, cell, Me.LookupCellFormula(cell))
            Try
                Select Case GetType(T)
                    Case GetType(Integer), GetType(Long), GetType(Byte), GetType(Double), GetType(Decimal), GetType(Boolean)
                        If Trim(Me.Workbook.Worksheets(cell.SheetName).GetValue(Of String)(MyExcelCellAddress.Row, MyExcelCellAddress.Column)) = Nothing Then
                            Return Nothing
                        Else
                            Return Me.Workbook.Worksheets(cell.SheetName).GetValue(Of T)(MyExcelCellAddress.Row, MyExcelCellAddress.Column)
                        End If
                    Case Else
                        Return Me.Workbook.Worksheets(cell.SheetName).GetValue(Of T)(MyExcelCellAddress.Row, MyExcelCellAddress.Column)
                End Select
            Catch ex As Exception
                Return Nothing
            End Try
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        Public Overrides Function TryLookupCellValue(Of T As Structure)(sheetName As String, rowIndex As Integer, columnIndex As Integer) As T?
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.IsMissingCalculatedCellValueFromFormulaCell(sheetName, rowIndex, columnIndex) Then Throw New MissingCalculatedCellValueException(Me.FilePath, sheetName, rowIndex, columnIndex, Me.LookupCellFormula(sheetName, rowIndex, columnIndex))
            Try
                Select Case GetType(T)
                    Case GetType(Integer), GetType(Long), GetType(Byte), GetType(Double), GetType(Decimal), GetType(Boolean)
                        If Trim(Me.Workbook.Worksheets(sheetName).GetValue(Of String)(rowIndex + 1, columnIndex + 1)) = Nothing Then
                            Return Nothing
                        Else
                            Return Me.Workbook.Worksheets(sheetName).GetValue(Of T)(rowIndex + 1, columnIndex + 1)
                        End If
                    Case Else
                        Return Me.Workbook.Worksheets(sheetName).GetValue(Of T)(rowIndex + 1, columnIndex + 1)
                End Select
            Catch ex As Exception
                Return Nothing
            End Try
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Overrides Function LookupCellValueAsObject(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Object
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.Workbook.Worksheets(sheetName) Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            If Me.IsMissingCalculatedCellValueFromFormulaCell(sheetName, rowIndex, columnIndex) Then Throw New MissingCalculatedCellValueException(Me.FilePath, sheetName, rowIndex, columnIndex, Me.LookupCellFormula(sheetName, rowIndex, columnIndex))
            Return Me.Workbook.Worksheets(sheetName).GetValue(rowIndex + 1, columnIndex + 1)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormula(cell As ExcelCell) As String
            Dim MyExcelCellAddress As ExcelCellAddress = New ExcelAddress(cell.Address).Start
            If Me.Workbook.Worksheets(cell.SheetName) Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(cell), "Sheet not found: " & cell.SheetName)
            Return CompuMaster.Data.Utils.StringNotEmptyOrNothing(Me.Workbook.Worksheets(cell.SheetName).Cells(MyExcelCellAddress.Row, MyExcelCellAddress.Column).Formula)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.Workbook.Worksheets(sheetName) Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            If rowIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rowIndex), "RowIndex " & rowIndex & " must be equal or bigger than 0")
            If columnIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex), "ColumnIndex " & columnIndex & " must be equal or bigger than 0")
            Return CompuMaster.Data.Utils.StringNotEmptyOrNothing(Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Formula)
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellIsLocked(cell As ExcelCell) As Boolean
            Dim MyExcelCellAddress As ExcelCellAddress = New ExcelAddress(cell.Address).Start
            Return Me.Workbook.Worksheets(cell.SheetName).Cells(MyExcelCellAddress.Row, MyExcelCellAddress.Column).Style.Locked
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellIsLocked(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Return Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Style.Locked
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub WriteCellValue(Of T)(cell As ExcelCell, value As T)
            Dim MyExcelCellAddress As ExcelCellAddress = New ExcelAddress(cell.Address).Start
            Me.Workbook.Worksheets(cell.SheetName).Cells(MyExcelCellAddress.Row, MyExcelCellAddress.Column).Formula = Nothing
            Me.Workbook.Worksheets(cell.SheetName).Cells(MyExcelCellAddress.Row, MyExcelCellAddress.Column).Value = value
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub WriteCellValue(Of T)(sheetName As String, rowIndex As Integer, columnIndex As Integer, value As T)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Formula = Nothing
            Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Value = value
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub WriteCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer, formula As String, immediatelyCalculateCellValue As Boolean)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Formula = formula
            If immediatelyCalculateCellValue Then
                Me.RecalculateCell(sheetName, rowIndex, columnIndex)
            Else
                Me.RecalculationRequired = True
            End If
        End Sub

        ''' <summary>
        ''' Attaches the calculation engine logger and clears previous log output.
        ''' </summary>
        Public Sub CalculationEngineAttachLogger()
            Me.CalculationEngineLog.FullLog.Clear()
            Me.CalculationEngineLog.ExceptionsLog.Clear()
            Me.Workbook.FormulaParserManager.AttachLogger(Me.CalculationEngineLog)
        End Sub

        ''' <summary>
        ''' Detaches the calculation engine logger.
        ''' </summary>
        Public Sub CalculationEngineDetachLogger()
            Me.Workbook.FormulaParserManager.DetachLogger()
        End Sub

        ''' <summary>
        ''' Gets the calculation engine log collector.
        ''' </summary>
        ''' <value>Messages produced by the calculation engine.</value>
        Public ReadOnly Property CalculationEngineLog As New FormulaParserLogger

        ''' <inheritdoc/>
        Public Overrides Sub RecalculateCell(sheetName As String, rowIndex As Integer, columnIndex As Integer, throwExceptionOnCalculationError As Boolean)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim target = Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1)
            If Not SupportsArrayFormulaCalculation AndAlso target.IsArrayFormula Then
                Dim address As New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All)
                Throw New FormulaComplexityNotSupportedException(address, target.Formula,
                    EngineName & " does not support calculating an array formula at " & address.Address(True) & ".")
            End If
            Try
                target.Calculate()
            Catch ex As NotImplementedException
                Dim address As New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All)
                Throw New FormulaComplexityNotSupportedException(address, LookupCellFormula(address),
                    EngineName & " does not implement the requested formula calculation at " & address.Address(True) & ".", ex)
            End Try
            If throwExceptionOnCalculationError AndAlso Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Value?.GetType Is GetType(CompuMaster.Epplus4.ExcelErrorValue) Then
                Dim Cell As New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All)
                Throw New NotSupportedException("Epplus calculation at " & Cell.Address(True) & " resulted in #" & UCase(CType(Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Value, CompuMaster.Epplus4.ExcelErrorValue).Type.ToString) & "!" & " for formula =" & Me.LookupCellFormula(Cell))
            End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RecalculateSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.CalculationModuleDisabled Then Throw New InvalidOperationException("Calculation engine is disabled, requested recalculation failed")
            Me.Workbook.Worksheets(sheetName).Calculate
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub CreateWorkbook()
            Me._WorkbookPackage = New CompuMaster.Epplus4.ExcelPackage()
            Me._WorkbookPackage.Compatibility.IsWorksheets1Based = False

            'set workbook FullCalcOnLoad always to False since it's already triggered using property of Me.AutoCalculationOnLoad
            Me.Workbook.FullCalcOnLoad = Me.AutoCalculationOnLoad 'unknown if executed after loading already completed or if it's a workbook setting with effect on opening as user in MS Excel, too
            Me.Workbook.Worksheets.Add("Sheet1")
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub LoadWorkbook(file As System.IO.FileInfo)
            If IsUnsupportedBinaryXlsFile(file) Then
                Throw New BinaryXlsFileNotSupportedException(file)
            End If
            If IsUnsupportedBinaryXlsbFile(file) Then
                Throw New BinaryXlsbFileNotSupportedException(file)
            End If
            Try
                If Me.PasswordForOpening <> Nothing Then
                    Me._WorkbookPackage = New CompuMaster.Epplus4.ExcelPackage(file, Me.PasswordForOpening)
                Else
                    Me._WorkbookPackage = New CompuMaster.Epplus4.ExcelPackage(file)
                End If
            Catch ex As Exception When IsUnsupportedBinaryXlsFile(file)
                Throw New BinaryXlsFileNotSupportedException(file, ex)
            Catch ex As Exception When IsPasswordProtectedFilePasswordMismatch(file)
                Throw New FilePasswordProtectedMismatchException(file, ex)
            End Try
            If String.Equals(file.Extension, ".xlsb", StringComparison.OrdinalIgnoreCase) Then
                Throw New BinaryXlsbFileNotSupportedException(file)
            End If
            Try
                Me._WorkbookPackage.Compatibility.IsWorksheets1Based = False
                RemoveSyntheticVba(file, Nothing)

                'set workbook FullCalcOnLoad always to False since it's already triggered using property of Me.AutoCalculationOnLoad
                Me.Workbook.FullCalcOnLoad = Me.AutoCalculationOnLoad 'unknown if executed after loading already completed or if it's a workbook setting with effect on opening as user in MS Excel, too
            Catch ex As System.Xml.XmlException
                Throw New FileCorruptedOrInvalidFileFormatException(file, ex)
            End Try
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub LoadWorkbook(data As Byte())
            Dim ms As New MemoryStream()
            ms.Write(data, 0, data.Length)
            ms.Position = 0
            Me.LoadWorkbook(ms)
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub LoadWorkbook(data As System.IO.Stream)
            If IsUnsupportedBinaryXlsData(data) Then
                Throw New BinaryXlsFileNotSupportedException(CType(Nothing, String))
            End If
            If IsUnsupportedBinaryXlsbData(data) Then
                Throw New BinaryXlsbFileNotSupportedException(CType(Nothing, String))
            End If
            Try
                If Me.PasswordForOpening <> Nothing Then
                    Me._WorkbookPackage = New CompuMaster.Epplus4.ExcelPackage(data, Me.PasswordForOpening)
                Else
                    Me._WorkbookPackage = New CompuMaster.Epplus4.ExcelPackage(data)
                End If
            Catch ex As Exception When IsUnsupportedBinaryXlsData(data)
                Throw New BinaryXlsFileNotSupportedException(CType(Nothing, String), ex)
            Catch ex As Exception When IsPasswordProtectedDataPasswordMismatch(data)
                Throw New FilePasswordProtectedMismatchException(CType(Nothing, String), ex)
            End Try
            Try
                Me._WorkbookPackage.Compatibility.IsWorksheets1Based = False
                RemoveSyntheticVba(Nothing, data)

                'set workbook FullCalcOnLoad always to False since it's already triggered using property of Me.AutoCalculationOnLoad
                Me.Workbook.FullCalcOnLoad = Me.AutoCalculationOnLoad 'unknown if executed after loading already completed or if it's a workbook setting with effect on opening as user in MS Excel, too
            Catch ex As System.Xml.XmlException
                Throw New FileCorruptedOrInvalidFileFormatException(CType(Nothing, String), ex)
            End Try
        End Sub

        Partial Private Sub RemoveSyntheticVba(file As FileInfo, data As Stream)
        End Sub

        Private Shared Function IsUnsupportedBinaryXlsFile(file As FileInfo) As Boolean
            Using stream As FileStream = file.OpenRead()
                Return IsUnsupportedBinaryXlsData(stream)
            End Using
        End Function

        Private Shared Function IsUnsupportedBinaryXlsbFile(file As FileInfo) As Boolean
            Using stream As FileStream = file.OpenRead()
                Return IsUnsupportedBinaryXlsbData(stream)
            End Using
        End Function

        Private Shared Function IsPasswordProtectedFilePasswordMismatch(file As FileInfo) As Boolean
            Using stream As FileStream = file.OpenRead()
                Return IsPasswordProtectedDataPasswordMismatch(stream)
            End Using
        End Function

        Private Shared Function IsUnsupportedBinaryXlsData(stream As Stream) As Boolean
            Return IsOleCompoundDocument(stream) AndAlso Not ContainsOleDirectoryName(stream, "EncryptedPackage")
        End Function

        Private Shared Function IsUnsupportedBinaryXlsbData(stream As Stream) As Boolean
            Return ContainsZipEntryName(stream, "xl/workbook.bin")
        End Function

        Private Shared Function IsPasswordProtectedDataPasswordMismatch(stream As Stream) As Boolean
            Return IsOleCompoundDocument(stream) AndAlso ContainsOleDirectoryName(stream, "EncryptedPackage")
        End Function

        Private Shared Function IsOleCompoundDocument(stream As Stream) As Boolean
            Dim header = ReadHeader(stream, 8)
            Dim oleHeader As Byte() = {&HD0, &HCF, &H11, &HE0, &HA1, &HB1, &H1A, &HE1}
            Return ContainsBytes(header, oleHeader)
        End Function

        Private Shared Function ContainsOleDirectoryName(stream As Stream, name As String) As Boolean
            Dim originalPosition As Long? = Nothing
            If stream.CanSeek Then originalPosition = stream.Position
            Try
                If stream.CanSeek Then stream.Position = 0
                Using copy As New MemoryStream()
                    stream.CopyTo(copy)
                    Dim data As Byte() = copy.ToArray()
                    Dim asciiNeedle As Byte() = Encoding.ASCII.GetBytes(name)
                    Dim unicodeNeedle As Byte() = Encoding.Unicode.GetBytes(name)
                    Return ContainsBytes(data, asciiNeedle) OrElse ContainsBytes(data, unicodeNeedle)
                End Using
            Finally
                If originalPosition.HasValue Then stream.Position = originalPosition.Value
            End Try
        End Function

        Private Shared Function ContainsZipEntryName(stream As Stream, name As String) As Boolean
            Dim originalPosition As Long? = Nothing
            If stream.CanSeek Then originalPosition = stream.Position
            Try
                If stream.CanSeek Then stream.Position = 0
                Using copy As New MemoryStream()
                    stream.CopyTo(copy)
                    Dim data As Byte() = copy.ToArray()
                    Dim asciiNeedle As Byte() = Encoding.ASCII.GetBytes(name)
                    Return ContainsBytes(data, asciiNeedle)
                End Using
            Finally
                If originalPosition.HasValue Then stream.Position = originalPosition.Value
            End Try
        End Function

        Private Shared Function ReadHeader(stream As Stream, count As Integer) As Byte()
            Dim originalPosition As Long? = Nothing
            If stream.CanSeek Then originalPosition = stream.Position
            Try
                If stream.CanSeek Then stream.Position = 0
                Dim buffer(count - 1) As Byte
                Dim read As Integer = 0
                While read < buffer.Length
                    Dim current = stream.Read(buffer, read, buffer.Length - read)
                    If current = 0 Then Exit While
                    read += current
                End While
                If read <> buffer.Length Then Array.Resize(buffer, read)
                Return buffer
            Finally
                If originalPosition.HasValue Then stream.Position = originalPosition.Value
            End Try
        End Function

        Private Shared Function ContainsBytes(data As Byte(), pattern As Byte()) As Boolean
            If pattern.Length = 0 OrElse data.Length < pattern.Length Then Return False
            For index As Integer = 0 To data.Length - pattern.Length
                Dim found As Boolean = True
                For patternIndex As Integer = 0 To pattern.Length - 1
                    If data(index + patternIndex) <> pattern(patternIndex) Then
                        found = False
                        Exit For
                    End If
                Next
                If found Then Return True
            Next
            Return False
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupLastCell(sheetName As String) As ExcelOps.ExcelCell
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim Sheet As CompuMaster.Epplus4.ExcelWorksheet = Me.Workbook.Worksheets(sheetName)
            If Sheet Is Nothing Then Throw New NullReferenceException("Sheet """ & sheetName & """ doesn't exist in workbook")
            Dim Result As ExcelCell
            If Sheet.Dimension Is Nothing Then
                Result = New ExcelOps.ExcelCell(sheetName, "A1", Nothing)
            Else
                Result = New ExcelOps.ExcelCell(sheetName, Sheet.Dimension.End.Address, Nothing)
            End If
            Dim LastMergedCell = Me.FindLastMergedCell(sheetName)
            If LastMergedCell IsNot Nothing Then
                Result = Tools.CombineCellAddresses(Result, LastMergedCell, Tools.CellAddressCombineMode.RightLowerCorner)
            End If
            Return Result
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupRowIndex(cell As ExcelOps.ExcelCell) As Integer
            Return New CompuMaster.Epplus4.ExcelCellAddress(cell.Address).Row - 1
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupColumnIndex(cell As ExcelOps.ExcelCell) As Integer
            Return New CompuMaster.Epplus4.ExcelCellAddress(cell.Address).Column - 1
        End Function

        Private Sub ValidateStructuralReferenceCompatibility(sheet As ExcelWorksheet, start As Integer, shiftsRows As Boolean, inserting As Boolean)
            If Me.LoadOptions.AllowKnownStructuralReferenceDifferences Then Return
            If sheet.Drawings.Any(Function(drawing) TypeOf drawing Is CompuMaster.Epplus4.Drawing.Chart.ExcelChart) Then
                RejectStructuralReferenceDifference("embedded chart placement may differ from Microsoft Excel after a row or column edit")
            End If

            For Each worksheet In Me.Workbook.Worksheets
                If UsesLegacyStructuralReferenceRewriter Then
                    If worksheet.Name.Contains("'"c) Then
                        RejectStructuralReferenceDifference("references to worksheet names containing an apostrophe may be corrupted")
                    End If
                    Dim root = worksheet.WorksheetXml?.DocumentElement
                    If root IsNot Nothing AndAlso root.LocalName = "worksheet" AndAlso root.GetNamespaceOfPrefix(String.Empty) <> root.NamespaceURI Then
                        RejectStructuralReferenceDifference("the worksheet XML uses a prefixed SpreadsheetML namespace that this engine may corrupt when saving")
                    End If
                End If

                If worksheet Is sheet Then Continue For
                For Each definition In worksheet.Names
                    If definition.Worksheet IsNot sheet OrElse definition.End Is Nothing Then Continue For
                    If start < If(shiftsRows, definition.End.Row, definition.End.Column) Then
                        RejectStructuralReferenceDifference("a name scoped to another worksheet refers to a range affected by the edit")
                    End If
                Next
            Next

            If sheet.Name.Contains("'"c) AndAlso Me.MergedCells(sheet.Name).Any(Function(area) start <= If(shiftsRows, area.AddressEnd.RowIndex, area.AddressEnd.ColumnIndex)) Then
                RejectStructuralReferenceDifference("cross-sheet references to merged cells on a worksheet whose name contains an apostrophe may be left unchanged")
            End If

            For Each excelTable In sheet.Tables
                If UsesLegacyStructuralReferenceRewriter AndAlso excelTable.Columns.Any(Function(column) Not String.IsNullOrEmpty(column.CalculatedColumnFormula)) Then
                    RejectStructuralReferenceDifference("calculated table columns may retain outdated formulas")
                End If
                If shiftsRows AndAlso inserting Then
                    Dim firstDataRow = excelTable.Address.Start.Row - 1 + If(excelTable.ShowHeader, 1, 0)
                    If start = firstDataRow OrElse (excelTable.ShowTotal AndAlso start = excelTable.Address.End.Row - 1) Then
                        RejectStructuralReferenceDifference("insertion at a table's first data row or totals row can leave references to table data outdated")
                    End If
                End If
            Next
        End Sub

        Private Sub RejectStructuralReferenceDifference(reason As String)
            Throw New StructuralReferenceCompatibilityException(Me.EngineName, reason)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RemoveRows(sheetName As String, startRowIndex As Integer, rows As Integer, updateFormulasAndReferences As Boolean)
            Me.ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If rows < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rows), "Row number must be a positive value or zero")
            If rows = 0 Then Return
            Dim Sheet As CompuMaster.Epplus4.ExcelWorksheet = Me.Workbook.Worksheets(sheetName)
            If Sheet Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            ValidateStructuralReferenceCompatibility(Sheet, startRowIndex, shiftsRows:=True, inserting:=False)
            If Sheet.Dimension Is Nothing Then Throw New ArgumentException("Specified worksheet is not a data worksheet")
            Sheet.DeleteRow(startRowIndex + 1, rows)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AddColumn(sheetName As String, columnIndex As Integer, columns As Integer, updateFormulasAndReferences As Boolean)
            Me.ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If columns < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columns), "Column number must be a positive value or zero")
            If columns = 0 Then Return
            Dim Sheet As CompuMaster.Epplus4.ExcelWorksheet = Me.Workbook.Worksheets(sheetName)
            If Sheet Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            ValidateStructuralReferenceCompatibility(Sheet, columnIndex, shiftsRows:=False, inserting:=True)
            Sheet.InsertColumn(columnIndex + 1, columns)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AddRow(sheetName As String, rowIndex As Integer, rows As Integer, updateFormulasAndReferences As Boolean)
            Me.ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If rows < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rows), "Row number must be a positive value or zero")
            If rows = 0 Then Return
            Dim Sheet As CompuMaster.Epplus4.ExcelWorksheet = Me.Workbook.Worksheets(sheetName)
            If Sheet Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            ValidateStructuralReferenceCompatibility(Sheet, rowIndex, shiftsRows:=True, inserting:=True)
            Sheet.InsertRow(rowIndex + 1, rows)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RemoveColumns(sheetName As String, startColumnIndex As Integer, columns As Integer, updateFormulasAndReferences As Boolean)
            Me.ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If columns < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columns), "Column number must be a positive value or zero")
            If columns = 0 Then Return
            Dim Sheet As CompuMaster.Epplus4.ExcelWorksheet = Me.Workbook.Worksheets(sheetName)
            If Sheet Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            ValidateStructuralReferenceCompatibility(Sheet, startColumnIndex, shiftsRows:=False, inserting:=False)
            Sheet.DeleteColumn(startColumnIndex + 1, columns)
        End Sub

        Private Shared Function IsEmptyStructuralCellRange(sheetName As String, rows As Integer, columns As Integer) As Boolean
            If String.IsNullOrEmpty(sheetName) Then Throw New ArgumentNullException(NameOf(sheetName))
            If rows < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rows))
            If columns < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columns))
            Return rows = 0 OrElse columns = 0
        End Function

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
            Dim Sheet As CompuMaster.Epplus4.ExcelWorksheet = Me.Workbook.Worksheets(sheetName)
            If Sheet.Dimension Is Nothing Then Throw New ArgumentException("Specified worksheet is not a data worksheet")
            Dim ws As ExcelWorksheet = Me.WorkbookPackage.Workbook.Worksheets.Item(rangeFirstCell.SheetName)
            ws.Cells(rangeFirstCell.Address & ":" & rangeLastCell.Address).Clear()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function IsEmptyCell(sheetName As String, ByVal rowIndex As Integer, ByVal columnIndex As Integer) As Boolean
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim Sheet As CompuMaster.Epplus4.ExcelWorksheet = Me.Workbook.Worksheets(sheetName)
            Return IsEmptyCell(Sheet, rowIndex, columnIndex)
        End Function

#Disable Warning CA1822 ' Member als statisch markieren
        ''' <summary>
        ''' Determines whether a cell contains empty content (cells with formulas are always considered as filled cells).
        ''' </summary>
        ''' <param name="sheet"></param>
        ''' <param name="rowIndex">Zero-based index</param>
        ''' <param name="columnIndex">Zero-based index</param>
        Private Overloads Function IsEmptyCell(ByVal sheet As CompuMaster.Epplus4.ExcelWorksheet, ByVal rowIndex As Integer, ByVal columnIndex As Integer) As Boolean
#Enable Warning CA1822 ' Member als statisch markieren
            If sheet.Cells(rowIndex + 1, columnIndex + 1).Formula <> Nothing Then
                Return False
            End If
            Dim value As Object = sheet.Cells(rowIndex + 1, columnIndex + 1).Value
            If value Is Nothing Then
                Return True
            ElseIf value.GetType Is GetType(String) AndAlso CType(value, String) = Nothing Then
                Return True
            Else
                Return False
            End If
        End Function

#Region "Inactive code"
#If False Then
    Private Function ReadCellData(ByVal sheet As OfficeOpenXml.ExcelWorksheet, cellAddress As OfficeOpenXml.ExcelCellAddress) As Object
        Dim value As Object
        Select Case LookupDotNetType(sheet.Cells(cellAddress.Address))
            Case VariantType.Empty
                value = DBNull.Value
            Case VariantType.Boolean
                value = CType(sheet.Cells(cellAddress.Address).Value, Boolean)
            Case VariantType.Error
                value = Double.NaN
            Case VariantType.Double
                'Handle as normal double
                value = CType(sheet.Cells(cellAddress.Address).Value, Double)
            Case VariantType.String
                Dim cellValue As String
                cellValue = CType(sheet.Cells(cellAddress.Address).Value, String)
                If cellValue <> "" AndAlso System.Environment.NewLine <> ControlChars.Lf Then
                    cellValue = Replace(cellValue, ControlChars.Lf, System.Environment.NewLine, , , CompareMethod.Binary)
                End If
                value = cellValue
            Case VariantType.Date
                If sheet.Cells(cellAddress.Address).Value.GetType Is GetType(Double) Then
                    value = sheet.Cells(cellAddress.Address).GetValue(Of DateTime)
                Else
                    value = CType(sheet.Cells(cellAddress.Address).Value, DateTime)
                End If
            Case VariantType.Decimal
                value = CType(sheet.Cells(cellAddress.Address).Value, Decimal)
            Case VariantType.Char
                value = CType(sheet.Cells(cellAddress.Address).Value, Char)
            Case VariantType.Byte
                value = CType(sheet.Cells(cellAddress.Address).Value, Byte)
            Case VariantType.Currency
                value = CType(sheet.Cells(cellAddress.Address).Value, Decimal)
            Case VariantType.Integer
                value = CType(sheet.Cells(cellAddress.Address).Value, Integer)
            Case VariantType.Long
                value = CType(sheet.Cells(cellAddress.Address).Value, Long)
            Case VariantType.Short
                value = CType(sheet.Cells(cellAddress.Address).Value, Short)
            Case VariantType.Single
                value = CType(sheet.Cells(cellAddress.Address).Value, Single)
            Case Else
                'Case VariantType.DataObject
                'Case VariantType.Array
                'Case VariantType.Null
                'Case VariantType.UserDefinedType
                'Case VariantType.Variant
                value = New NotImplementedException("Error in sheet cell " & cellAddress.Address & "
            Unknown cell type")
        End Select
        If value.GetType Is GetType(String) AndAlso CType(value, String) = "" Then
            'Handle situation that a cell might contain a "" instead of a blank value because of some user-defined Excel formulas which shall return "blank" cell content by using "" - irrespective to the regular column data type
            'e.g. following formula: =IF($F6=I$1;1;"")
            value = DBNull.Value
        End If
        Return value
    End Function

    'Private Function NumberToDateTime(value As Double) As DateTime
    '    Return DateTime.FromOADate(value)
    'End Function

    Private Function LookupDotNetType(xlsCell As OfficeOpenXml.ExcelRange) As VariantType
        If xlsCell Is Nothing OrElse xlsCell.Value Is Nothing Then
            Return VariantType.Empty
        Else
            Select Case xlsCell.Value.GetType
                Case GetType(String)
                    Return VariantType.String
                Case GetType(Double)
                    If IsDateTimeFormat(xlsCell.Style.Numberformat.Format) Then
                        Return VariantType.Date
                    Else
                        Return VariantType.Double
                    End If
                Case GetType(Boolean)
                    Return VariantType.Boolean
                Case GetType(DateTime)
                    Return VariantType.Date
                Case GetType(OfficeOpenXml.ExcelErrorValue)
                    Return VariantType.Error
                Case Else
                    Return VariantType.Object
            End Select
        End If
    End Function

    ''' <summary>
    ''' Detect custom date/time format strings which haven't been detected by Epplus.
    ''' </summary>
    ''' <param name="cellFormat"></param>
    ''' <returns></returns>
    Private Function IsDateTimeFormat(cellFormat As String) As Boolean
        If cellFormat = "" Then
            Return False
        ElseIf cellFormat.StartsWith("yyyy-MM-dd") OrElse cellFormat.StartsWith("HH
            mm
            ss") Then
            Return True
        Else
            Return False
        End If
    End Function

#Region "Inactive code"
    '    ''' <summary>
    '    '''     Lookup the (zero-based) index number of a work sheet
    '    ''' </summary>
    '    ''' <param name="workbook">The excel workbook</param>
    '    ''' <param name="worksheetName">A work sheet name</param>
    '    ''' <returns>-1 if the sheet name doesn't exist, otherwise its index value</returns>
    '    Private Function ResolveWorksheetIndex(ByVal workbook As OfficeOpenXml.ExcelPackage, ByVal worksheetName As String) As Integer
    '        Dim sheetIndex As Integer = -1
    '        For MyCounter As Integer = 0 To workbook.Workbook.Worksheets.Count - 1
    '            Dim sheet As OfficeOpenXml.ExcelWorksheet = workbook.Workbook.Worksheets(MyCounter + 1)
    '            If sheet.Name.ToLower = worksheetName.ToLower Then
    '                sheetIndex = MyCounter
    '            End If
    '        Next
    '        Return sheetIndex
    '    End Function

    '    ''' <param name="workbook">The excel workbook</param>
    '    ''' <param name="sheetName">A sheet name</param>
    '    ''' <returns>An excel sheet</returns>
    '    Private Function LookupWorksheet(ByVal workbook As OfficeOpenXml.ExcelPackage, ByVal sheetName As String) As OfficeOpenXml.ExcelWorksheet
    '        Dim resolvedIndex As Integer = ResolveWorksheetIndex(workbook, sheetName)
    '        If resolvedIndex = -1 Then
    '            Throw New Exception("Worksheet """ & sheetName & """ hasn't been found")
        End If
    '        Else
    '            Return workbook.Workbook.Worksheets(resolvedIndex + 1)
    '        End If
    '    End Function

    '    ''' <summary>
    '    ''' Lookup if the value is a DateTime value and not a normal number
    '    ''' </summary>
    '    ''' <param name="cell"></param>
    '    ''' <returns>True for DateTime, False for Number(Double)</returns>
    '    ''' <remarks></remarks>
    '    Private Function IsDateTimeInsteadOfNumber(ByVal cell As OfficeOpenXml.ExcelRange) As Boolean
    '        Dim numFormat As String = cell.Style.Numberformat.Format
    '        If numFormat.ToLowerInvariant.Contains("y"c) OrElse numFormat.ToLowerInvariant.Contains("m"c) OrElse numFormat.ToLowerInvariant.Contains("d"c) OrElse numFormat.ToLowerInvariant.Contains("h"c) Then
    '            Try
    '                DateTime.FromOADate(CType(cell.Value, Double))
    '                Return True
    '            Catch
    '                Return False
    '            End Try
    '        Else
    '            Return False
    '        End If

    '    End Function
#End If
#End Region

        ''' <inheritdoc/>
        ''' <remarks></remarks>
        Public Overrides Function LookupCellFormattedText(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Try
                Dim CellValue As Object = Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Value
                If CellValue IsNot Nothing AndAlso CellValue.GetType() Is GetType(Boolean) AndAlso Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Style.Numberformat.Format = "General" Then
                    Return ReadLegacyCellValue(Of String)(sheetName, rowIndex, columnIndex)
                Else
                    Return Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Text
                End If
            Catch ex As InvalidCastException
                Dim CellValue As Object = Me.Workbook.Worksheets(sheetName).GetValue(rowIndex + 1, columnIndex + 1)
                If CellValue.GetType Is GetType(CompuMaster.Epplus4.ExcelErrorValue) Then
                    Return CType(CellValue, CompuMaster.Epplus4.ExcelErrorValue).ToString
                Else
                    Throw
                End If
            Catch ex As Exception
                Return "#ERROR: " & ex.Message
            End Try
        End Function

        '''' <summary>
        '''' Try to lookup the cell's value to a string anyhow
        '''' </summary>
        '''' <param name="cell"></param>
        '''' <returns></returns>
        '''' <remarks></remarks>
        'Private Overloads Function LookupCellFormattedText(ByVal cell As EpplusFreeOfficeOpenXml.ExcelRange) As String
        '    Try
        '        Dim CellValue As Object = cell.Value
        '        If CellValue IsNot Nothing AndAlso CellValue.GetType() Is GetType(Boolean) AndAlso cell.Style.Numberformat.Format = "General" Then
        '            Return Me.LookupCellValue(Of String)(cell)
        '        Else
        '            Return cell.Text
        '        End If
        '    Catch ex As InvalidCastException
        '        Dim CellValue As Object = cell.Value
        '        If CellValue.GetType Is GetType(EpplusFreeOfficeOpenXml.ExcelErrorValue) Then
        '            Dim ErrorValue As String = CType(CellValue, EpplusFreeOfficeOpenXml.ExcelErrorValue).ToString
        '            Return ErrorValue
        '        Else
        '            Throw
        '        End If
        '    Catch ex As Exception
        '        Return "#ERROR: " & ex.Message
        '    End Try
        'End Function

        ''' <inheritdoc/>
        Public Overrides Sub UnprotectSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets.Item(sheetName).Protection.IsProtected = False
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub ProtectSheet(sheetName As String, level As ProtectionLevel)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Select Case level
                Case ProtectionLevel.StandardWithInsertDeleteRows
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSelectUnlockedCells = True
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSelectLockedCells = True
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowDeleteRows = True
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowInsertRows = True
                Case ProtectionLevel.Standard
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSelectUnlockedCells = True
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSelectLockedCells = True
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowDeleteRows = False
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowInsertRows = False
                Case ProtectionLevel.SelectAndEditUnlockedCellsOnly
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSelectUnlockedCells = True
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSelectLockedCells = False
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowDeleteRows = False
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowInsertRows = False
                Case ProtectionLevel.SelectAndEditAllCellsButNoFurtherEditing
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSelectUnlockedCells = True
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSelectLockedCells = True
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowDeleteRows = False
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowInsertRows = False
                Case ProtectionLevel.SelectNoCellsAndNoEditing
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSelectUnlockedCells = False
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSelectLockedCells = False
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowDeleteRows = False
                    Me.Workbook.Worksheets.Item(sheetName).Protection.AllowInsertRows = False
                Case Else
                    Throw New NotImplementedException
            End Select
            'Me.Workbook.Worksheets.Item(sheetName).Protection.AllowInsertingHyperlinks = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.AllowEditScenarios = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.AllowEditObject = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.AllowDeleteColumns = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.AllowInsertColumns = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.AllowFormatCells = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.AllowFormatColumns = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.AllowFormatRows = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.AllowSort = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.AllowPivotTables = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.AllowAutoFilter = False
            Me.Workbook.Worksheets.Item(sheetName).Protection.IsProtected = True
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub RecalculateAllInternal()
            If Me.CalculationModuleDisabled Then Throw New FeatureDisabledException("Calculation engine")
            CompuMaster.Epplus4.CalculationExtension.Calculate(Me.Workbook)
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Please note: this property is a workbook property (not an engine property!)</remarks>
        Public Overrides Property AutoCalculationEnabledWorkbookSetting As Boolean
            Get
                If Me._WorkbookPackage IsNot Nothing Then
                    Return (Me.Workbook.CalcMode = ExcelCalcMode.Automatic)
                Else
                    Return MyBase.AutoCalculationEnabledWorkbookSetting
                End If
            End Get
            Set(value As Boolean)
                MyBase.AutoCalculationEnabledWorkbookSetting = value
                If Me._WorkbookPackage IsNot Nothing Then
                    If value Then
                        Me.Workbook.CalcMode = ExcelCalcMode.Automatic
                    Else
                        Me.Workbook.CalcMode = ExcelCalcMode.Manual
                    End If
                End If
            End Set
        End Property

        ''' <inheritdoc/>
        Public Overrides Function IsProtectedSheet(sheetName As String) As Boolean
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Return Me.Workbook.Worksheets.Item(sheetName).Protection.IsProtected
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub RemoveSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets.Delete(sheetName)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AddSheet(sheetName As String, beforeSheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim ws As ExcelWorksheet = Me.Workbook.Worksheets.Add(sheetName)
            If beforeSheetName <> Nothing Then Me.Workbook.Worksheets.MoveBefore(sheetName, beforeSheetName)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub CloseExcelAppInstance()
            Me.Close()
            'No external excel engine application to close
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub UnhideSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets.Item(sheetName).Hidden = eWorkSheetHidden.Visible
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub HideSheet(sheetName As String, stronglyHide As Boolean)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If stronglyHide Then
                Me.Workbook.Worksheets.Item(sheetName).Hidden = eWorkSheetHidden.VeryHidden
            Else
                Me.Workbook.Worksheets.Item(sheetName).Hidden = eWorkSheetHidden.Hidden
            End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function IsHiddenSheet(sheetName As String) As Boolean
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Return Me.Workbook.Worksheets.Item(sheetName).Hidden <> eWorkSheetHidden.Visible
        End Function

        ''' <summary>
        ''' Writes a data table to a worksheet and replaces existing worksheet content.
        ''' </summary>
        ''' <param name="dataTable">Data table to write.</param>
        ''' <param name="sheetName">Worksheet name.</param>
        Public Sub WriteTableToSheet(dataTable As DataTable, sheetName As String)

            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim WorkSheet As CompuMaster.Epplus4.ExcelWorksheet = Me.Workbook.Worksheets(sheetName)
            WorkSheet.Cells.Clear()

            'Paste the column headers
            For ColCounter As Integer = 0 To dataTable.Columns.Count - 1
                Dim headline As String = dataTable.Columns(ColCounter).ColumnName
                WorkSheet.Cells(1, ColCounter + 1).Value = headline
                WorkSheet.Cells(1, ColCounter + 1).Style.Font.Bold = True
                WorkSheet.Cells(1, ColCounter + 1).Style.Border.Bottom.Style = CompuMaster.Epplus4.Style.ExcelBorderStyle.Medium
                WorkSheet.Cells(1, ColCounter + 1).Style.Border.Bottom.Color.SetColor(System.Drawing.Color.FromArgb(0, 0, 0))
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
                        WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = Nothing
                    ElseIf value.GetType Is GetType(String) Then
                        'Excel requires line-breaks to be an LF character only, not a windows typical CR+LF
                        Dim cell As CompuMaster.Epplus4.ExcelRange = WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1)
                        If CType(value, String) <> Nothing Then
                            value = Replace(CType(value, String), ControlChars.CrLf, ControlChars.Lf) 'Windows line breaks
                            value = Replace(CType(value, String), ControlChars.Cr, ControlChars.Lf) 'Mac or Linux line break
                        End If
                        cell.Formula = ""
                        cell.Value = value
                    ElseIf value.GetType Is GetType(DateTime) Then
                        Dim datevalue As DateTime = CType(value, DateTime)
                        Try
                            'Re-create datevalue to strip off any other additional properties
                            datevalue = New DateTime(datevalue.Year, datevalue.Month, datevalue.Day, datevalue.Hour, datevalue.Minute, datevalue.Second, datevalue.Millisecond)
                            'Write back the new cell value
                            If datevalue = New DateTime Then
                                WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = Nothing
                            Else
                                'WorkSheet.Workbook.DateTimeToNumber(datevalue)
                                WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = datevalue
                                If dataTable.Columns(ColCounter).ExtendedProperties.ContainsKey("Format") Then
                                    WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Style.Numberformat.Format = CType(dataTable.Columns(ColCounter).ExtendedProperties("Format"), String)
                                Else
                                    WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Style.Numberformat.Format = "yyyy-MM-dd HH:mm:ss"
                                End If
                            End If
                        Catch ex As Exception
                            Throw New InvalidOperationException("Error writing a date/time value """ & datevalue.ToString(System.Globalization.CultureInfo.InvariantCulture) & """ in row " & (RowCounter + 1), ex)
                        End Try
                    ElseIf value.GetType Is GetType(Decimal) Then
                        Dim decimalValue As Decimal = CType(value, Decimal)
                        WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = decimalValue
                    ElseIf value.GetType Is GetType(Double) Then
                        Dim doubleValue As Double = CType(value, Double)
                        If doubleValue = Double.PositiveInfinity Then
                            WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = CompuMaster.Epplus4.ExcelErrorValue.Values.Num
                        ElseIf doubleValue = Double.NegativeInfinity Then
                            WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = CompuMaster.Epplus4.ExcelErrorValue.Values.Num
                        ElseIf Double.IsNaN(doubleValue) Then
                            WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = CompuMaster.Epplus4.ExcelErrorValue.Values.Div0
                        ElseIf Double.Epsilon = doubleValue Then
                            'too small number would be rounded to just 0
                            WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = CompuMaster.Epplus4.ExcelErrorValue.Values.Num
                        Else
                            WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = CType(value, Double)
                        End If
                    ElseIf value.GetType Is GetType(Int16) OrElse value.GetType Is GetType(Int32) Then
                        WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = CType(value, Int32)
                    ElseIf value.GetType Is GetType(Int64) Then
                        WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = CType(value, Double)
                    ElseIf value.GetType Is GetType(Boolean) Then
                        WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = CType(value, Boolean)
                    Else
                        WorkSheet.Cells(RowCounter + 1 + 1, ColCounter + 1).Value = CType(value, Object).ToString
                    End If
                Next
            Next

            ' Auto size all worksheet columns which contain data
            For MyCounter As Integer = 1 To WorkSheet.Dimension.End.Column
                WorkSheet.Column(MyCounter).AutoFit(0.5)
            Next

            WorkSheet.TabColor = System.Drawing.Color.Black
        End Sub

        ''' <inheritdoc/>
        Public Overrides Function LookupCellErrorValue(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim CellValue As Object = ReadLegacyCellValueAsObject(sheetName, rowIndex, columnIndex)
            If CellValue IsNot Nothing AndAlso CellValue.GetType Is GetType(CompuMaster.Epplus4.ExcelErrorValue) Then
                Return CType(CellValue, CompuMaster.Epplus4.ExcelErrorValue).ToString
            Else
                Return Nothing
            End If
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub ClearSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.Workbook.Worksheets(sheetName).Cells.Clear()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub CopySheetContentInternal(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If targetWorkbook.GetType IsNot GetType(EpplusFreeExcelDataOperations) Then Throw New NotSupportedException("Excel engines must be the same for source and target workbook for copying worksheets")
            'Me.Workbook.Worksheets.Copy(sheetName, targetSheetName)
            Throw New NotSupportedException("Epplus doesn't support copying of sheets with data + formats + locks")
            Dim LastCell As ExcelCell = Me.LookupLastCell(sheetName)
            targetWorkbook.ClearSheet(targetSheetName)
            Me.Workbook.Worksheets(sheetName).Cells(1, 1, LastCell.RowIndex + 1, LastCell.ColumnIndex + 1).Copy(CType(targetWorkbook, EpplusFreeExcelDataOperations).Workbook.Worksheets(targetSheetName).Cells)
            'Me.Workbook.Worksheets(sheetName).Cells.Copy(CType(targetWorkbook, EpplusExcelDataOperations).Workbook.Worksheets(targetSheetName).Cells)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub SelectCell(cell As ExcelCell)
            If cell.SheetName = Nothing Then Throw New ArgumentException("Sheet name required", NameOf(cell))
            Dim WorkSheet As CompuMaster.Epplus4.ExcelWorksheet = Me.Workbook.Worksheets(cell.SheetName)
            WorkSheet.Select(cell.Address(False), False)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub RemoveVbaProject()
            Try
                If Me.Workbook.VbaProject IsNot Nothing Then
                    'known to fail with files saved by newer MS Excel versions
                    'failure is not critical since next Me.Workbook.RemoveVBAProject() also does some cleanups to delete VBA from file
                    '=> so we just ignore these errors here
                    Me.Workbook.VbaProject.Remove()
                End If
            Catch ex As NullReferenceException
            Catch ex As System.IO.EndOfStreamException
            End Try
            Me.Workbook.RemoveVBAProject()
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Function MergedCells(sheetName As String) As List(Of ExcelOps.ExcelRange)
            Dim Result As New List(Of ExcelOps.ExcelRange)
            If Me.Workbook.Worksheets(sheetName) Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            Dim AllMergedCells = Me.Workbook.Worksheets(sheetName).MergedCells()
            For MyCounter As Integer = 0 To AllMergedCells.Count - 1
                If AllMergedCells(MyCounter) IsNot Nothing Then
                    Result.Add(New ExcelOps.ExcelRange(sheetName, AllMergedCells(MyCounter)))
                Else
                    'unexpected situation: merged cell is nothing, but obviously can exist in collection of some XLSX files of real world sometimes, probably a bug in Epplus library after deleting sheets or merged cells?
                End If
            Next
            Return Result
        End Function

        ''' <inheritdoc/>
        Public Overrides Function IsMergedCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.Workbook.Worksheets(sheetName) Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            Return Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Merge
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub UnMergeCells(sheetName As String, rowIndex As Integer, columnIndex As Integer)
            Me.Workbook.Worksheets(sheetName).Cells(IsMergedCellOfRange(sheetName, rowIndex, columnIndex)).Merge = False
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub MergeCells(sheetName As String, fromRowIndex As Integer, fromColumnIndex As Integer, toRowIndex As Integer, toColumnIndex As Integer)
            Me.Workbook.Worksheets(sheetName).Cells(fromRowIndex + 1, fromColumnIndex + 1, toRowIndex + 1, toColumnIndex + 1).Merge = True
        End Sub

        ''' <summary>
        ''' Gets the merged range address containing the specified cell.
        ''' </summary>
        ''' <param name="sheetName">Worksheet name.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        ''' <returns>The merged range address.</returns>
        Public Function IsMergedCellOfRange(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            Return Me.Workbook.Worksheets(sheetName).MergedCells(Me.Workbook.Worksheets(sheetName).GetMergeCellId(rowIndex + 1, columnIndex + 1) - 1)
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String)
            Me.Workbook.Worksheets(sheetName).Cells.AutoFitColumns()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String, minimumWidth As Double)
            Me.Workbook.Worksheets(sheetName).Cells.AutoFitColumns(minimumWidth)
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String, columnIndex As Integer)
            Me.Workbook.Worksheets(sheetName).Column(columnIndex + 1).AutoFit()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub AutoFitColumns(sheetName As String, columnIndex As Integer, minimumWidth As Double)
            Me.Workbook.Worksheets(sheetName).Column(columnIndex + 1).AutoFit(minimumWidth)
        End Sub

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property HasVbaProject As Boolean
            Get
                Return Me.Workbook.VbaProject IsNot Nothing
            End Get
        End Property

        ''' <inheritdoc/>
        Public Overrides Function ExportChartSheetImage(chartSheetName As String) As System.Drawing.Image
            Throw New NotSupportedException("Exporting drawings/charts not supported by Epplus engine")
        End Function

        ''' <inheritdoc/>
        Public Overrides Function ExportChartImage(workSheetName As String) As System.Drawing.Image()
            Throw New NotSupportedException("Exporting drawings/charts not supported by Epplus engine")
        End Function

        ''' <inheritdoc/>
        Protected Overrides Function ShouldRenderHtmlWorksheetCharts(worksheetName As String, options As HtmlSheetExportOptions) As Boolean
            ValidateHtmlExportRange(options)
            Dim pictures = options.PictureOutputMode = HtmlPictureOutputMode.Embed OrElse options.PictureOutputMode = HtmlPictureOutputMode.Files
            Dim charts = options.ChartOutputMode = HtmlChartOutputMode.Embed OrElse options.ChartOutputMode = HtmlChartOutputMode.Files
            For Each item As CompuMaster.Epplus4.Drawing.ExcelDrawing In Me.Workbook.Worksheets(worksheetName).Drawings
                Dim kind As String
                If pictures AndAlso TypeOf item Is CompuMaster.Epplus4.Drawing.ExcelPicture Then
                    kind = "picture"
                ElseIf charts AndAlso TypeOf item Is CompuMaster.Epplus4.Drawing.Chart.ExcelChart Then
                    kind = "chart"
                Else
                    Continue For
                End If
                If item.From IsNot Nothing AndAlso (options.LastRowIndex.HasValue AndAlso item.From.Row > options.LastRowIndex.Value OrElse
                    options.LastColumnIndex.HasValue AndAlso item.From.Column > options.LastColumnIndex.Value) Then Continue For
                If item.To IsNot Nothing AndAlso (item.To.Row < options.FirstRowIndex OrElse item.To.Row = options.FirstRowIndex AndAlso item.To.RowOff = 0 OrElse
                    item.To.Column < options.FirstColumnIndex OrElse item.To.Column = options.FirstColumnIndex AndAlso item.To.ColumnOff = 0) Then Continue For
                Throw New NotSupportedException($"The {EngineName} engine cannot export {kind} '{item.Name}' from worksheet '{worksheetName}' to HTML.")
            Next
            Return False
        End Function

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property DefaultHtmlExportResourceLimits As HtmlExportResourceLimits
            Get
                Return HtmlExportResourceLimits.Default
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides Sub ExportSheetToHtmlInternal(worksheetName As String, sb As StringBuilder, options As HtmlSheetExportOptions)
            RenderWorksheetHtml(worksheetName, CreateHtmlExportWriter(sb, options), options)
        End Sub

        ''' <inheritdoc/>
        Protected Overloads Overrides Sub RenderWorksheetHtml(worksheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions)
            RenderWorksheetHtml(Me.Workbook.Worksheets(worksheetName), output, options)
        End Sub

    End Class

End Namespace
