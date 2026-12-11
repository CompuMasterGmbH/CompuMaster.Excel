Option Strict On
Option Explicit On

Imports System.ComponentModel
Imports System.Data
Imports System.IO
Imports System.Text
Imports CompuMaster.Epplus4
Imports CompuMaster.Epplus4.FormulaParsing
Imports CompuMaster.Epplus4.FormulaParsing.Logging

Namespace ExcelOps

    ''' <summary>
    ''' An Excel operations engine based on Epplus 4 with its LGPL license.
    ''' </summary>
    ''' <remarks>
    ''' For licensing issues of origin Epplus 4 project, please see https://github.com/JanKallman/EPPlus
    ''' </remarks>
    Public Class EpplusFreeExcelDataOperations
        Inherits ExcelDataOperationsBase

        Private Sub SavePackage(destination As FileInfo)
            If _discardSavedChartCaches Then
                SaveStagedPackage(destination)
            ElseIf PasswordForOpening <> Nothing Then
                WorkbookPackage.SaveAs(destination, PasswordForOpening)
            Else
                WorkbookPackage.SaveAs(destination)
            End If
        End Sub

        Private Sub SavePackageStream(destination As FileInfo, output As Stream)
            WorkbookPackage.File = destination
            WorkbookPackage.SaveAs(output)
        End Sub

        Private Sub WriteEncryptedPackage(destination As FileInfo, packageStream As Stream, output As Stream, password As String)
            Using cleaned As New ExcelPackage(packageStream)
                cleaned.File = destination
                cleaned.Encryption.Version = WorkbookPackage.Encryption.Version
                cleaned.Encryption.Algorithm = WorkbookPackage.Encryption.Algorithm
                cleaned.SaveAs(output, password)
            End Using
        End Sub


        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property DefaultCalculationOptions As ExcelEngineDefaultOptions
            Get
                Return New ExcelEngineDefaultOptions(False, True)
            End Get
        End Property

        Private Const UsesLegacyStructuralReferenceRewriter As Boolean = True

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property AutomaticallyUpdatesFormulasAndReferencesForStructuralChanges As Boolean
            Get
                Return True
            End Get
        End Property

        ''' <inheritdoc/>
        ''' <remarks>EPPlus 4 supports empty selections as a no-op and rejects nonempty partial cell insertions.</remarks>
        Public Overrides Sub AddCells(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer, shiftDirection As CellInsertShiftDirection, updateFormulasAndReferences As Boolean)
            If IsEmptyStructuralCellRange(sheetName, rows, columns) Then Return
            Throw New NotSupportedException(Me.EngineName & " doesn't expose a supported public cell insert API")
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>EPPlus 4 supports empty selections as a no-op and rejects nonempty partial cell removals.</remarks>
        Public Overrides Sub RemoveCells(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer, shiftDirection As CellRemoveShiftDirection, updateFormulasAndReferences As Boolean)
            If IsEmptyStructuralCellRange(sheetName, rows, columns) Then Return
            Throw New NotSupportedException(Me.EngineName & " doesn't expose a supported public cell remove API")
        End Sub

        ''' <summary>
        ''' Creates or opens a workbook (reminder: set System.Threading.Thread.CurrentThread.CurrentCulture as required BEFORE creating the instance to ensure the engine uses the correct culture later on).
        ''' </summary>
        ''' <param name="file">Path to a file which shall be loaded or null if a new workbook shall be created</param>
        ''' <param name="mode">Open an existing file or (re)create a new file</param>
        ''' <param name="options">File and engine options</param>
        Public Sub New(file As String, mode As OpenMode, options As ExcelDataOperationsOptions)
            MyBase.New(file, mode, options)
        End Sub

        ''' <summary>
        ''' Creates a new workbook or creates an uninitialized instance of this Excel engine.
        ''' </summary>
        ''' <param name="mode">Mode used to open the workbook.</param>
        Public Sub New(mode As OpenMode)
            MyBase.New(mode)
        End Sub

        ''' <summary>
        ''' Creates a new workbook or creates an uninitialized instance of this Excel engine.
        ''' </summary>
        ''' <param name="mode">Mode used to open the workbook.</param>
        ''' <param name="options">Options controlling the operation.</param>
        Public Sub New(mode As OpenMode, options As ExcelDataOperationsOptions)
            MyBase.New(mode, options)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="options">File and engine options</param>
        Public Sub New(data As Byte(), options As ExcelDataOperationsOptions)
            MyBase.New(data, options)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="options">File and engine options</param>
        Public Sub New(data As System.IO.Stream, options As ExcelDataOperationsOptions)
            MyBase.New(data, options)
        End Sub

        ''' <summary>
        ''' Creates or opens a workbook.
        ''' </summary>
        ''' <param name="file">Workbook file.</param>
        ''' <param name="mode">Mode used to open the workbook.</param>
        ''' <param name="readOnly">Whether the workbook is opened read-only.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        ''' <param name="disableInitialCalculation">Whether calculation is disabled while the workbook is loaded.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(file As String, mode As OpenMode, [readOnly] As Boolean, passwordForOpening As String, disableInitialCalculation As Boolean)
            MyBase.New(file, mode, Not disableInitialCalculation, False, [readOnly], passwordForOpening)
        End Sub

        ''' <summary>
        ''' Creates or opens a workbook.
        ''' </summary>
        ''' <param name="file">Workbook file.</param>
        ''' <param name="mode">Mode used to open the workbook.</param>
        ''' <param name="readOnly">Whether the workbook is opened read-only.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(file As String, mode As OpenMode, [readOnly] As Boolean, passwordForOpening As String)
            MyBase.New(file, mode, False, True, [readOnly], passwordForOpening)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As Byte(), passwordForOpening As String)
            MyBase.New(data, False, True, passwordForOpening)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        ''' <param name="disableInitialCalculation">Whether calculation is disabled while the workbook is loaded.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As Byte(), passwordForOpening As String, disableInitialCalculation As Boolean)
            MyBase.New(data, Not disableInitialCalculation, True, passwordForOpening)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As System.IO.Stream, passwordForOpening As String)
            MyBase.New(data, False, True, passwordForOpening)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        ''' <param name="disableInitialCalculation">Whether calculation is disabled while the workbook is loaded.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As System.IO.Stream, passwordForOpening As String, disableInitialCalculation As Boolean)
            MyBase.New(data, Not disableInitialCalculation, True, passwordForOpening)
        End Sub

        ''' <summary>
        ''' Creates a new instance for accessing Excel workbooks (still requires creating or loading of a workbook).
        ''' </summary>
        ''' <param name="passwordForOpeningOnNextTime">Pre-define encryption password on future save actions</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(passwordForOpeningOnNextTime As String)
            MyBase.New(False, True, True, passwordForOpeningOnNextTime)
        End Sub

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property EngineName As String
            Get
                Return "Epplus 4 (LGPL)"
            End Get
        End Property

        Private _WorkbookPackage As CompuMaster.Epplus4.ExcelPackage
        ''' <summary>
        ''' Gets the underlying EPPlus workbook package.
        ''' </summary>
        ''' <value>The underlying workbook package.</value>
        Public ReadOnly Property WorkbookPackage As CompuMaster.Epplus4.ExcelPackage
            Get
                If Me._WorkbookPackage Is Nothing Then
                    Throw New InvalidOperationException("Workbook has already been closed")
                End If
                Return Me._WorkbookPackage
            End Get
        End Property

        ''' <summary>
        ''' Gets the underlying EPPlus workbook.
        ''' </summary>
        ''' <value>The underlying workbook instance.</value>
        Public ReadOnly Property Workbook As CompuMaster.Epplus4.ExcelWorkbook
            Get
                If Me._WorkbookPackage Is Nothing Then
                    Throw New InvalidOperationException("Workbook has already been closed")
                End If
                Return Me._WorkbookPackage.Workbook
            End Get
        End Property

        ''' <summary>
        ''' Resets the calculated cell value from a cell with formula to force MS Excel calculation engine to recalculate the cell value.
        ''' </summary>
        ''' <remarks>Subsequent saves also drop caches for linked chart data and saved chart previews.</remarks>
        Public Sub ResetCellValueFromFormulaCellInWholeWorkbook()
            _discardSavedChartCaches = True
            For Each worksheet In Workbook.Worksheets
                If Not TypeOf worksheet Is ExcelChartsheet Then ResetCellValueFromFormulaCell(worksheet.Name)
            Next
        End Sub

        ''' <summary>
        ''' Resets the calculated cell value from a cell with formula to force MS Excel calculation engine to recalculate the cell value.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        Public Sub ResetCellValueFromFormulaCell(sheetName As String)
            Dim LastCell As ExcelCell = Me.LookupLastCell(sheetName)
            For MyRowIndexCounter As Integer = 0 To LastCell.RowIndex
                For MyColIndexCounter As Integer = 0 To LastCell.ColumnIndex
                    If Me.Workbook.Worksheets(sheetName).Cells(MyRowIndexCounter + 1, MyColIndexCounter + 1).Formula <> Nothing Then
                        Me.ResetCellValueFromFormulaCell(sheetName, MyRowIndexCounter, MyColIndexCounter)
                    End If
                Next
            Next
        End Sub

        ''' <summary>
        ''' Resets the calculated cell value from a cell with formula to force MS Excel calculation engine to recalculate the cell value.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        Public Sub ResetCellValueFromFormulaCell(sheetName As String, rowIndex As Integer, columnIndex As Integer)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim CurrentCellFormula As String = Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Formula
            If CurrentCellFormula = Nothing Then
                Throw New ArgumentException("Cell " & New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All).Address(True) & " doesn't contain a formula")
            End If
            Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).ClearCachedCalculatedFormulaValue()
            Me.RecalculationRequired = True
        End Sub

        ''' <summary>
        ''' Resets the calculated cell value from a cell with formula to force MS Excel calculation engine to recalculate the cell value.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        Public Sub ResetCellValueFromFormulaCell(cell As ExcelCell)
            Dim MyExcelCellAddress As ExcelCellAddress = New ExcelAddress(cell.Address).Start
            Dim CurrentCellFormula As String = Me.Workbook.Worksheets(cell.SheetName).Cells(MyExcelCellAddress.Row, MyExcelCellAddress.Column).Formula
            If CurrentCellFormula = Nothing Then
                Throw New ArgumentException("Cell " & cell.Address(True) & " doesn't contain a formula", NameOf(cell))
            End If
            Me.Workbook.Worksheets(cell.SheetName).Cells(MyExcelCellAddress.Row, MyExcelCellAddress.Column).ClearCachedCalculatedFormulaValue()
            Me.RecalculationRequired = True
        End Sub

        ''' <summary>
        ''' Gets whether the workbook some cells which got a formula without a calculated value.
        ''' </summary>
        ''' <returns>The first formula cell without a cached calculated value, or <see langword="Nothing"/> when none is found.</returns>
        Public Function FindMissingCalculatedCellValueFromFormulaCell() As List(Of MissingCalculatedCellValueException)
            Dim Result As New List(Of MissingCalculatedCellValueException)
            Dim AllSheetNames As List(Of String) = Me.SheetNames
            For Each SheetName As String In AllSheetNames
                Result.AddRange(Me.FindMissingCalculatedCellValueFromFormulaCell(SheetName))
            Next
            Return Result
        End Function

        ''' <summary>
        ''' Gets whether the specified sheet some cells which got a formula without a calculated value.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The first formula cell without a cached calculated value, or <see langword="Nothing"/> when none is found.</returns>
        Public Function FindMissingCalculatedCellValueFromFormulaCell(sheetName As String) As List(Of MissingCalculatedCellValueException)
            Dim Result As New List(Of MissingCalculatedCellValueException)
            Dim LastCell As ExcelCell = Me.LookupLastCell(sheetName)
            For MyRowIndexCounter As Integer = 0 To LastCell.RowIndex
                For MyColIndexCounter As Integer = 0 To LastCell.ColumnIndex
                    Dim CellFormula As String = Me.Workbook.Worksheets(sheetName).Cells(MyRowIndexCounter + 1, MyColIndexCounter + 1).Formula
                    If CellFormula <> Nothing Then
                        If Me.IsMissingCalculatedCellValueFromFormulaCell(sheetName, MyRowIndexCounter, MyColIndexCounter) Then
                            Result.Add(New MissingCalculatedCellValueException(Me.FilePath, sheetName, MyRowIndexCounter, MyColIndexCounter, CellFormula))
                        End If
                    End If
                Next
            Next
            Return Result
        End Function

        ''' <summary>
        ''' Gets whether the workbook some cells which got a formula without a calculated value.
        ''' </summary>
        ''' <returns><see langword="True"/> if a formula cell has no cached calculated value; otherwise, <see langword="False"/>.</returns>
        Public Function HasMissingCalculatedCellValueFromFormulaCell() As Boolean
            Dim AllSheetNames As List(Of String) = Me.SheetNames
            For Each SheetName As String In AllSheetNames
                Dim Result As Boolean = Me.HasMissingCalculatedCellValueFromFormulaCell(SheetName)
                If Result = True Then
                    Return True
                End If
            Next
            Return False
        End Function

        ''' <summary>
        ''' Gets whether the specified sheet some cells which got a formula without a calculated value.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns><see langword="True"/> if a formula cell has no cached calculated value; otherwise, <see langword="False"/>.</returns>
        Public Function HasMissingCalculatedCellValueFromFormulaCell(sheetName As String) As Boolean
            Dim LastCell As ExcelCell = Me.LookupLastCell(sheetName)
            For MyRowIndexCounter As Integer = 0 To LastCell.RowIndex
                For MyColIndexCounter As Integer = 0 To LastCell.ColumnIndex
                    Dim CellFormula As String = Me.Workbook.Worksheets(sheetName).Cells(MyRowIndexCounter + 1, MyColIndexCounter + 1).Formula
                    If CellFormula <> Nothing Then
                        If Me.IsMissingCalculatedCellValueFromFormulaCell(sheetName, MyRowIndexCounter, MyColIndexCounter) Then
                            Return True
                        End If
                    End If
                Next
            Next
            Return False
        End Function

        ''' <summary>
        ''' Gets whether the specified cell got a formula without a calculated value.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        ''' <returns><see langword="True"/> if a formula cell has no cached calculated value; otherwise, <see langword="False"/>.</returns>
        Public Function IsMissingCalculatedCellValueFromFormulaCell(cell As ExcelCell) As Boolean
            Dim MyExcelCellAddress As ExcelCellAddress = New ExcelAddress(cell.Address).Start
            If Me.Workbook.Worksheets(cell.SheetName) Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(cell), "Sheet not found: " & cell.SheetName)
            Dim CheckResult As Boolean = Me.Workbook.Worksheets(cell.SheetName).Cells(MyExcelCellAddress.Row, MyExcelCellAddress.Column).HasMissingCachedCalculatedFormulaValue()
            If CheckResult = True AndAlso Tools.IsFormulaWithoutCellReferences(Me.Workbook.Worksheets(cell.SheetName).Cells(MyExcelCellAddress.Row, MyExcelCellAddress.Column).Formula) Then
                Me.Workbook.Worksheets(cell.SheetName).Cells(MyExcelCellAddress.Row, MyExcelCellAddress.Column).Calculate
                CheckResult = False
            End If
            Return CheckResult
        End Function

        ''' <summary>
        ''' Gets whether the specified cell got a formula without a calculated value.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        ''' <returns><see langword="True"/> if a formula cell has no cached calculated value; otherwise, <see langword="False"/>.</returns>
        Public Function IsMissingCalculatedCellValueFromFormulaCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If Me.Workbook.Worksheets(sheetName) Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            Dim CheckResult As Boolean = Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).HasMissingCachedCalculatedFormulaValue()
            If CheckResult = True AndAlso Tools.IsFormulaWithoutCellReferences(Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Formula) Then
                Me.Workbook.Worksheets(sheetName).Cells(rowIndex + 1, columnIndex + 1).Calculate
                CheckResult = False
            End If
            Return CheckResult
        End Function

        Private Const SupportsArrayFormulaCalculation As Boolean = False

        ''' <inheritdoc/>
        Public Overrides Function HasMissingCachedFormulaResult(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            If String.IsNullOrEmpty(sheetName) Then Throw New ArgumentNullException(NameOf(sheetName))
            If rowIndex < 0 OrElse rowIndex >= 1048576 Then Throw New ArgumentOutOfRangeException(NameOf(rowIndex))
            If columnIndex < 0 OrElse columnIndex >= 16384 Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex))
            Dim worksheet = Workbook.Worksheets(sheetName)
            If worksheet Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            Dim target = worksheet.Cells(rowIndex + 1, columnIndex + 1)
            Return target.HasMissingCachedCalculatedFormulaValue()
        End Function

        ''' <inheritdoc/>
        Public Overrides Function SelectedSheetName() As String
            If Me.Workbook.Worksheets.Count = 0 Then Return Nothing
            Return Me.Workbook.Worksheets(Me.Workbook.View.ActiveTab).Name
        End Function

        ''' <inheritdoc/>
        Public Overrides Sub SelectSheet(sheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim CurrentSheetNames = Me.SheetNames
            If CurrentSheetNames.Contains(sheetName) = False Then
                Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet name not found: " & sheetName)
            End If
            Dim RequestedSheetIndex As Integer = CurrentSheetNames.IndexOf(sheetName)
            'Me.SelectSheet(RequestedSheetIndex)
            Me.Workbook.Worksheets(sheetName).Select()
            'Me.Workbook.Worksheets(RequestedSheetIndex).Select()
            'If Me.SelectedSheetName <> sheetName Then
            '    Throw New InvalidOperationException("Sheet selection requested for """ & sheetName & """, but after selection the active tab was """ & Workbook.Worksheets(Me.Workbook.View.ActiveTab).Name & """")
            'End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub SelectSheet(sheetIndex As Integer)
            Me.SelectSheet(Me.SheetNames(sheetIndex))
            Return
            Me.Workbook.Worksheets(sheetIndex + 1).Select() 'Worksheets collection always uses 1-based index (independent of Epplus compatibility setting)
            If Me.Workbook.View.ActiveTab <> sheetIndex Then
                Throw New InvalidOperationException("Sheet selection requested for index """ & sheetIndex & """, but after selection the active tab was """ & Me.Workbook.View.ActiveTab & """")
            End If
        End Sub

#Region "Colors and Theming (Helpers for e.g. ExportSheetToHtmlInternal)"
        ''' <summary>
        ''' Zentrale Farbauflösung inkl. Cache.
        ''' </summary>
        ''' <remarks>
        ''' Die Farbauflösung erfolgt inkl. Cache für:
        ''' <list type="bullet">
        ''' <item>Rgb (ARGB oder RGB)</item>
        ''' <item>Theme (0..11) mit Tint</item>
        ''' <item>Indexed (kleine Palette, 64=auto)</item>
        ''' </list>
        ''' </remarks>
        ''' <returns>Gibt "#RRGGBB" oder Nothing zurück.</returns>
        Private Shared Function ExcelColorToCssHex(color As CompuMaster.Epplus4.Style.ExcelColor,
                                                   cache As IDictionary(Of String, String), themeColors As String()) As String
            If color Is Nothing Then Return Nothing

            Dim ColorCacheKeyName As String = BuildColorCacheKey(color)
            Dim hex As String = Nothing

            If Not String.IsNullOrEmpty(ColorCacheKeyName) AndAlso cache.TryGetValue(ColorCacheKeyName, hex) Then
                Return hex
            End If

            ' 1) Direkter RGB/ARGB?
            If Not String.IsNullOrEmpty(color.Rgb) Then
                Dim v = color.Rgb.Trim()
                If v.Length = 8 Then
                    hex = "#" & v.Substring(2) ' ARGB -> RRGGBB
                ElseIf v.Length = 6 Then
                    hex = "#" & v
                End If
                If hex IsNot Nothing AndAlso color.Tint <> 0 Then hex = ApplyTint(hex, CDbl(color.Tint))
                'Add to cache if valid and return hex
                If Not String.IsNullOrEmpty(ColorCacheKeyName) AndAlso Not String.IsNullOrEmpty(hex) AndAlso hex.Length = 7 AndAlso hex(0) = "#"c Then
                    cache(ColorCacheKeyName) = hex
                End If
                Return hex
            End If

            ' 2) Theme-Farbe (0..11) + Tint
            Dim themeIdx As Integer
            If Not String.IsNullOrEmpty(color.Theme) AndAlso Integer.TryParse(color.Theme, themeIdx) Then
                hex = If(themeIdx >= 0 AndAlso themeIdx < themeColors.Length, themeColors(themeIdx), Nothing)
                If Not String.IsNullOrEmpty(hex) Then
                    Dim tint As Double = CDbl(color.Tint)
                    If Math.Abs(tint) > Double.Epsilon Then
                        hex = ApplyTint(hex, tint)
                    End If
                    'Add to cache if valid and return hex
                    If Not String.IsNullOrEmpty(ColorCacheKeyName) AndAlso Not String.IsNullOrEmpty(hex) AndAlso hex.Length = 7 AndAlso hex(0) = "#"c Then
                        cache(ColorCacheKeyName) = hex
                    End If
                    Return hex
                End If
            End If

            ' 3) Indexed-Farben (kleine, praxisnahe Palette)
            Dim idx As Integer = color.Indexed
            If idx > 0 AndAlso idx <> 64 Then
                hex = IndexedColor(idx)
                If Not String.IsNullOrEmpty(hex) Then
                    'Add to cache if valid and return hex
                    If Not String.IsNullOrEmpty(ColorCacheKeyName) AndAlso Not String.IsNullOrEmpty(hex) AndAlso hex.Length = 7 AndAlso hex(0) = "#"c Then
                        cache(ColorCacheKeyName) = hex
                    End If
                    Return hex
                End If
            End If

            ' nichts gefunden
            Return Nothing

        End Function

        ''' <summary>
        ''' Konstruiert einen stabilen Schlüssel für die Cache-Map.
        ''' </summary>
        ''' <param name="color"></param>
        ''' <returns></returns>
        Private Shared Function BuildColorCacheKey(color As CompuMaster.Epplus4.Style.ExcelColor) As String
            If color Is Nothing Then Return Nothing

            If Not String.IsNullOrEmpty(color.Rgb) Then
                Return "rgb:" & color.Rgb & ":" & Convert.ToString(color.Tint, Globalization.CultureInfo.InvariantCulture)
            End If

            If Not String.IsNullOrEmpty(color.Theme) Then
                Dim tintStr As String = Convert.ToString(color.Tint, Globalization.CultureInfo.InvariantCulture)
                Return "theme:" & color.Theme & ":" & tintStr
            End If

            If color.Indexed <> 0 Then
                Return "idx:" & color.Indexed
            End If

            ' Kein stabiler Key
            Return Nothing
        End Function
#End Region

#Region "HTML Export"

        ''' <summary>
        ''' Rendert ein einzelnes Worksheet als vollständiges HTML-Dokument (UTF-8).
        ''' Kompatibel zu EPPlus 4.5.x (kein Lizenz-Setup nötig).
        ''' </summary>
        Private Overloads Sub RenderWorksheetHtml(ws As ExcelWorksheet, output As HtmlExportWriter, options As HtmlSheetExportOptions)

            ValidateHtmlExportRange(options)
            Dim headerRowIndexes = options.EffectiveTableHeaderRowIndexes()
            If ws Is Nothing OrElse ws.Dimension Is Nothing Then
                output.AppendLine(options.EffectiveHtmlForEmptySheet())
                Return
            End If

            Dim firstRow = ws.Dimension.Start.Row
            Dim lastRow = ws.Dimension.End.Row
            Dim firstCol = ws.Dimension.Start.Column
            Dim lastCol = ws.Dimension.End.Column

            ' Merged extents are part of the used range even when only the master cell has a value.
            For Each addr In ws.MergedCells
                Dim range = ws.Cells(addr)
                firstRow = Math.Min(firstRow, range.Start.Row)
                lastRow = Math.Max(lastRow, range.End.Row)
                firstCol = Math.Min(firstCol, range.Start.Column)
                lastCol = Math.Max(lastCol, range.End.Column)
            Next
            firstRow = Math.Max(firstRow, options.FirstRowIndex + 1)
            lastRow = Math.Min(lastRow, options.LastRowIndex.GetValueOrDefault(lastRow - 1) + 1)
            firstCol = Math.Max(firstCol, options.FirstColumnIndex + 1)
            lastCol = Math.Min(lastCol, options.LastColumnIndex.GetValueOrDefault(lastCol - 1) + 1)
            If firstRow > lastRow OrElse firstCol > lastCol Then
                output.AppendLine(options.EffectiveHtmlForEmptySheet())
                Return
            End If

            output.ReserveWorksheet(lastRow - firstRow + 1, lastCol - firstCol + 1)

            ' --- Cache für Farbauflösungen (pro Methodenaufruf) ---
            Dim colorCache As New Dictionary(Of String, String)(StringComparer.Ordinal)
            Dim themeColors = ReadThemeColorPalette(ws.Workbook.ThemeXml)

            ' --- Merge-Map vorbereiten ---
            Dim mergeTopLeft As New Dictionary(Of String, (RowSpan As Integer, ColSpan As Integer))()
            Dim coveredByMergedCellsMasterCell As New HashSet(Of String)()
            For Each addr In ws.MergedCells
                Dim range = ws.Cells(addr)
                Dim RowStartIndex As Integer = range.Start.Row, ColumnStartIndex = range.Start.Column
                Dim RowEndIndex As Integer = range.End.Row, ColumnEndIndex = range.End.Column
                If RowEndIndex < firstRow OrElse RowStartIndex > lastRow OrElse ColumnEndIndex < firstCol OrElse ColumnStartIndex > lastCol Then Continue For
                If RowStartIndex < firstRow OrElse RowEndIndex > lastRow OrElse ColumnStartIndex < firstCol OrElse ColumnEndIndex > lastCol Then
                    Throw New ArgumentException("The HTML export range partially intersects merged cells '" & addr & "' on worksheet '" & ws.Name & "'. Export the entire merged range or exclude it.", NameOf(options))
                End If
                Dim keyTL = ExportSheetToHtmlInternal_CellAddressKey(RowStartIndex, ColumnStartIndex)
                mergeTopLeft(keyTL) = ((RowEndIndex - RowStartIndex + 1), (ColumnEndIndex - ColumnStartIndex + 1))
                For RowIndex As Integer = RowStartIndex To RowEndIndex
                    For ColumnIndex = ColumnStartIndex To ColumnEndIndex
                        If Not (RowIndex = RowStartIndex AndAlso ColumnIndex = ColumnStartIndex) Then coveredByMergedCellsMasterCell.Add(ExportSheetToHtmlInternal_CellAddressKey(RowIndex, ColumnIndex))
                    Next
                Next
            Next

            output.Append("<table class=""").AppendEncoded(options.TableCssClassName).Append(""">")

            For RowIndex = firstRow To lastRow
                output.Append("<tr>")
                Dim tag As String = If(headerRowIndexes IsNot Nothing AndAlso headerRowIndexes.Contains(RowIndex - 1), "th", "td")
                For ColumnIndex = firstCol To lastCol
                    Dim CellAddressKey = ExportSheetToHtmlInternal_CellAddressKey(RowIndex, ColumnIndex)
                    If coveredByMergedCellsMasterCell.Contains(CellAddressKey) Then Continue For

                    Dim cell = ws.Cells(RowIndex, ColumnIndex)

                    ' --- Merge-Attribute ---
                    Dim rowspan As Integer = 1, colspan As Integer = 1
                    If mergeTopLeft.ContainsKey(CellAddressKey) Then
                        rowspan = mergeTopLeft(CellAddressKey).RowSpan
                        colspan = mergeTopLeft(CellAddressKey).ColSpan
                    End If

                    ' --- Styles extrahieren ---
                    Dim styles As New List(Of String)

                    ' Horizontal-Align
                    Select Case cell.Style.HorizontalAlignment
                        Case Style.ExcelHorizontalAlignment.Center : styles.Add("text-align:center")
                        Case Style.ExcelHorizontalAlignment.Right : styles.Add("text-align:right")
                        Case Style.ExcelHorizontalAlignment.Justify : styles.Add("text-align:justify")
                        Case Else : styles.Add("text-align:left")
                    End Select

                    ' Font
                    If cell.Style.Font IsNot Nothing Then
                        If cell.Style.Font.Bold Then styles.Add("font-weight:bold")
                        If cell.Style.Font.Italic Then styles.Add("font-style:italic")
                        If cell.Style.Font.UnderLine Then styles.Add("text-decoration:underline")
                        Dim fc = ExcelColorToCssHex(cell.Style.Font.Color, colorCache, themeColors)
                        If Not String.IsNullOrEmpty(fc) Then styles.Add("color:" & fc)
                    End If

                    ' Hintergrund (PatternColor bevorzugen, dann BackgroundColor)
                    If cell.Style.Fill IsNot Nothing AndAlso cell.Style.Fill.PatternType <> Style.ExcelFillStyle.None Then
                        Dim bg As String = Nothing
                        If cell.Style.Fill.PatternType = Style.ExcelFillStyle.Solid Then
                            bg = ExcelColorToCssHex(cell.Style.Fill.PatternColor, colorCache, themeColors)
                            If String.IsNullOrEmpty(bg) Then
                                bg = ExcelColorToCssHex(cell.Style.Fill.BackgroundColor, colorCache, themeColors)
                            End If
                        Else
                            ' bei anderen Pattern-Typen beide prüfen
                            bg = ExcelColorToCssHex(cell.Style.Fill.BackgroundColor, colorCache, themeColors)
                            If String.IsNullOrEmpty(bg) Then
                                bg = ExcelColorToCssHex(cell.Style.Fill.PatternColor, colorCache, themeColors)
                            End If
                        End If
                        If Not String.IsNullOrEmpty(bg) Then styles.Add("background-color:" & bg)
                    End If

                    ' Zeilenumbruch
                    If cell.Style.WrapText Then styles.Add("white-space:pre-wrap")

                    Dim styleAttr As String = If(styles.Count > 0, $" style=""{String.Join(";", styles)}""", "")

                    ' Inhalt (Text = bereits nach NumberFormat formatiert)
                    Dim content As String = ResolveHtmlCellText(ws.Name, RowIndex - 1, ColumnIndex - 1, options, Function() cell.Text)
                    If String.IsNullOrEmpty(content) Then content = " "

                    ' Zelle schreiben
                    output.Append("<" & tag)
                    If rowspan > 1 Then output.Append(" rowspan=""" & rowspan & """")
                    If colspan > 1 Then output.Append(" colspan=""" & colspan & """")
                    output.Append(styleAttr)
                    output.Append(">"c)
                    output.AppendEncoded(content)
                    output.Append("</" & tag & ">")
                Next
                output.AppendLine("</tr>")
            Next

            output.AppendLine("</table>")
        End Sub

        ' ---------- Helpers ----------

        Private Shared Function ExportSheetToHtmlInternal_CellAddressKey(r As Integer, c As Integer) As String
            Return r.ToString() & "|" & c.ToString()
        End Function

#End Region

#Disable Warning CA1034 ' Nested types should not be visible
        ''' <summary>
        ''' Collects EPPlus formula parser log messages.
        ''' </summary>
        Public Class FormulaParserLogger
#Enable Warning CA1034 ' Nested types should not be visible
            Implements CompuMaster.Epplus4.FormulaParsing.Logging.IFormulaParserLogger

            ''' <summary>
            ''' Gets the complete formula parser log.
            ''' </summary>
            ''' <value>All messages recorded while processing the workbook.</value>
            Public ReadOnly Property FullLog As New System.Text.StringBuilder
            ''' <summary>
            ''' Gets formula parser exception messages.
            ''' </summary>
            ''' <value>Exceptions recorded while processing the workbook.</value>
            Public ReadOnly Property ExceptionsLog As New System.Text.StringBuilder

            ''' <summary>
            ''' Logs a formula parser exception.
            ''' </summary>
            ''' <param name="context">Formula parser context.</param>
            ''' <param name="ex">Exception to log.</param>
            Public Sub Log(context As ParsingContext, ex As Exception) Implements IFormulaParserLogger.Log
                Me.FullLog.AppendLine("ERROR at " & context.ToString & ": " & ex.ToString)
                Me.ExceptionsLog.AppendLine("ERROR at " & context.ToString & ": " & ex.Message)
            End Sub

            ''' <summary>
            ''' Logs a formula parser warning for a parsing context.
            ''' </summary>
            ''' <param name="context">Formula parser context.</param>
            ''' <param name="message">Warning message to log.</param>
            Public Sub Log(context As ParsingContext, message As String) Implements IFormulaParserLogger.Log
                Me.FullLog.AppendLine("WARNING at " & context.Scopes.ToString & ": " & message)
            End Sub

            ''' <summary>
            ''' Logs a formula parser warning.
            ''' </summary>
            ''' <param name="message">Warning message to log.</param>
            Public Sub Log(message As String) Implements IFormulaParserLogger.Log
                Me.FullLog.AppendLine("WARNING: " & message)
            End Sub

            ''' <summary>
            ''' Logs that a cell was counted by the formula parser.
            ''' </summary>
            Public Sub LogCellCounted() Implements IFormulaParserLogger.LogCellCounted
                Me.FullLog.AppendLine("INFO: CellCounted")
            End Sub

            ''' <summary>
            ''' Logs a formula function call.
            ''' </summary>
            ''' <param name="func">Function name to log.</param>
            Public Sub LogFunction(func As String) Implements IFormulaParserLogger.LogFunction
                Me.FullLog.AppendLine("FUNC: " & func)
            End Sub

            ''' <summary>
            ''' Logs a formula function call with elapsed time.
            ''' </summary>
            ''' <param name="func">Function name to log.</param>
            ''' <param name="milliseconds">Elapsed time in milliseconds.</param>
            Public Sub LogFunction(func As String, milliseconds As Long) Implements IFormulaParserLogger.LogFunction
                Me.FullLog.AppendLine("FUNC: " & func & " (required " & milliseconds & " ms)")
            End Sub

#Region "IDisposable Support"
            Private disposedValue As Boolean ' Dient zur Erkennung redundanter Aufrufe.

            ' IDisposable
            ''' <summary>
            ''' Releases resources used by the formula parser logger.
            ''' </summary>
            ''' <param name="disposing"><see langword="True"/> to release managed resources; otherwise, <see langword="False"/>.</param>
            Protected Overridable Sub Dispose(disposing As Boolean)
                If Not disposedValue Then
                    If disposing Then
                        ' TODO: verwalteten Zustand (verwaltete Objekte) entsorgen.
                    End If

                    ' TODO: nicht verwaltete Ressourcen (nicht verwaltete Objekte) freigeben und Finalize() weiter unten überschreiben.
                    ' TODO: große Felder auf Null setzen.
                End If
                disposedValue = True
            End Sub

            ' TODO: Finalize() nur überschreiben, wenn Dispose(disposing As Boolean) weiter oben Code zur Bereinigung nicht verwalteter Ressourcen enthält.
            'Protected Overrides Sub Finalize()
            '    ' Ändern Sie diesen Code nicht. Fügen Sie Bereinigungscode in Dispose(disposing As Boolean) weiter oben ein.
            '    Dispose(False)
            '    MyBase.Finalize()
            'End Sub

            ' Dieser Code wird von Visual Basic hinzugefügt, um das Dispose-Muster richtig zu implementieren.
            ''' <summary>
            ''' Releases resources used by the formula parser logger.
            ''' </summary>
            Public Sub Dispose() Implements IDisposable.Dispose
                ' Ändern Sie diesen Code nicht. Fügen Sie Bereinigungscode in Dispose(disposing As Boolean) weiter oben ein.
                Dispose(True)
                ' TODO: Auskommentierung der folgenden Zeile aufheben, wenn Finalize() oben überschrieben wird.
                GC.SuppressFinalize(Me)
            End Sub
#End Region
        End Class

    End Class

End Namespace
