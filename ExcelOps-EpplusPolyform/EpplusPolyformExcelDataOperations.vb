Option Strict On
Option Explicit On

Imports System.ComponentModel
Imports System.Data
Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Windows.Input
Imports SpreadsheetDocumentType = DocumentFormat.OpenXml.SpreadsheetDocumentType
Imports DocumentFormat.OpenXml.Packaging
Imports OfficeOpenXml
Imports OfficeOpenXml.Drawing
Imports OfficeOpenXml.FormulaParsing
Imports OfficeOpenXml.FormulaParsing.Logging

Namespace ExcelOps

    ''' <summary>
    ''' An Excel operations engine based on Epplus with its Polyform license.
    ''' </summary>
    ''' <remarks>
    ''' Correct licensing required, see <see cref="LicenseContext"/> and https://www.epplussoftware.com/en/LicenseOverview
    ''' </remarks>
    Public Class EpplusPolyformExcelDataOperations
        Inherits ExcelDataOperationsBase

        Private Sub RemoveSyntheticVba(file As FileInfo, data As Stream)
            ' EPPlus 8.7 creates an in-memory VBA project when it opens a macro-enabled
            ' workbook whose package has no VBA part. Keep the serialized workbook state.
            If Workbook.VbaProject Is Nothing Then Return
            If file IsNot Nothing Then
                Using input = file.OpenRead()
                    RemoveSyntheticVbaFromPackage(input)
                End Using
            ElseIf data.CanSeek Then
                Dim originalPosition = data.Position
                Try
                    data.Position = 0
                    RemoveSyntheticVbaFromPackage(data)
                Finally
                    data.Position = originalPosition
                End Try
            End If
        End Sub

        Private Sub RemoveSyntheticVbaFromPackage(input As Stream)
            If WorkbookPackage.Encryption.IsEncrypted Then
                Using decrypted = ExcelEncryption.DecryptPackage(input, PasswordForOpening)
                    decrypted.Position = 0
                    RemoveSyntheticVbaFromZip(decrypted)
                End Using
            Else
                RemoveSyntheticVbaFromZip(input)
            End If
        End Sub

        Private Sub RemoveSyntheticVbaFromZip(input As Stream)
            Using archive As New IO.Compression.ZipArchive(input, IO.Compression.ZipArchiveMode.Read, leaveOpen:=True)
                If Not archive.Entries.Any(Function(entry) String.Equals(entry.FullName, "xl/vbaProject.bin", StringComparison.OrdinalIgnoreCase)) Then
                    Workbook.RemoveVBAProject()
                End If
            End Using
        End Sub

        Private Shared Function IsTemplate(destination As FileInfo) As Boolean
            Return destination.Extension.Equals(".xltx", StringComparison.OrdinalIgnoreCase) OrElse
                destination.Extension.Equals(".xltm", StringComparison.OrdinalIgnoreCase)
        End Function

        Private Sub SavePackage(destination As FileInfo)
            ' The native template option handles the workbook structure. Check the
            ' serialized type because EPPlus can retain a package Default entry and
            ' chooses macro capability from the presence of a VBA project.
            Dim destinationType = GetDestinationType(destination.Extension)
            SaveStagedPackage(destination, Sub(stream) SetDocumentType(stream, destinationType))
        End Sub

        Private Shared Function GetDestinationType(extension As String) As SpreadsheetDocumentType
            Select Case extension.ToLowerInvariant()
                Case ".xltx"
                    Return SpreadsheetDocumentType.Template
                Case ".xltm"
                    Return SpreadsheetDocumentType.MacroEnabledTemplate
                Case ".xlsm"
                    Return SpreadsheetDocumentType.MacroEnabledWorkbook
                Case Else
                    Return SpreadsheetDocumentType.Workbook
            End Select
        End Function

        Private Shared Sub SetDocumentType(packageStream As Stream, expected As SpreadsheetDocumentType)
            Using document = SpreadsheetDocument.Open(packageStream, True)
                If document.DocumentType <> expected Then document.ChangeDocumentType(expected)
            End Using
        End Sub

        Private Sub SavePackageStream(destination As FileInfo, output As Stream)
            WorkbookPackage.SaveAs(output, Sub(options) options.SaveAsTemplate = IsTemplate(destination))
        End Sub

        Private Sub WriteEncryptedPackage(destination As FileInfo, packageStream As Stream, output As Stream, password As String)
            Dim encryption = WorkbookPackage.Encryption
            Using encrypted = ExcelEncryption.EncryptPackage(packageStream, password, encryption.Version, encryption.Algorithm)
                encrypted.Position = 0
                encrypted.CopyTo(output)
            End Using
        End Sub


        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property DefaultCalculationOptions As ExcelEngineDefaultOptions
            Get
                Return New ExcelEngineDefaultOptions(False, False)
            End Get
        End Property

        Private Const UsesLegacyStructuralReferenceRewriter As Boolean = False

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property AutomaticallyUpdatesFormulasAndReferencesForStructuralChanges As Boolean
            Get
                Return True
            End Get
        End Property

        ''' <inheritdoc/>
        ''' <remarks>Nonempty edits use the native EPPlus reference updates and require <paramref name="updateFormulasAndReferences"/> to be true.</remarks>
        Public Overrides Sub AddCells(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer, shiftDirection As CellInsertShiftDirection, updateFormulasAndReferences As Boolean)
            If IsEmptyStructuralCellRange(sheetName, rows, columns) Then Return
            ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If shiftDirection <> CellInsertShiftDirection.ShiftCellsDown AndAlso shiftDirection <> CellInsertShiftDirection.ShiftCellsRight Then
                Throw New ArgumentOutOfRangeException(NameOf(shiftDirection))
            End If
            Dim vertical = shiftDirection = CellInsertShiftDirection.ShiftCellsDown
            Dim range = GetStructuralCellRange(sheetName, rowIndex, columnIndex, rows, columns, vertical, inserting:=True)
            Try
                range.Insert(If(vertical, eShiftTypeInsert.Down, eShiftTypeInsert.Right))
            Catch ex As InvalidOperationException When IsStructuralCellCollision(ex)
                Throw New NotSupportedException(Me.EngineName & " cannot insert cells into this worksheet structure.", ex)
            End Try
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Nonempty edits use the native EPPlus reference updates and require <paramref name="updateFormulasAndReferences"/> to be true.</remarks>
        Public Overrides Sub RemoveCells(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer, shiftDirection As CellRemoveShiftDirection, updateFormulasAndReferences As Boolean)
            If IsEmptyStructuralCellRange(sheetName, rows, columns) Then Return
            ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences)
            If shiftDirection <> CellRemoveShiftDirection.ShiftCellsUp AndAlso shiftDirection <> CellRemoveShiftDirection.ShiftCellsLeft Then
                Throw New ArgumentOutOfRangeException(NameOf(shiftDirection))
            End If
            Dim vertical = shiftDirection = CellRemoveShiftDirection.ShiftCellsUp
            Dim range = GetStructuralCellRange(sheetName, rowIndex, columnIndex, rows, columns, vertical, inserting:=False)
            Try
                range.Delete(If(vertical, eShiftTypeDelete.Up, eShiftTypeDelete.Left))
            Catch ex As InvalidOperationException When IsStructuralCellCollision(ex)
                Throw New NotSupportedException(Me.EngineName & " cannot remove cells from this worksheet structure.", ex)
            End Try
        End Sub

        Private Function GetStructuralCellRange(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer,
                                                vertical As Boolean, inserting As Boolean) As OfficeOpenXml.ExcelRange
            If rowIndex < 0 OrElse rowIndex >= ExcelPackage.MaxRows Then Throw New ArgumentOutOfRangeException(NameOf(rowIndex))
            If columnIndex < 0 OrElse columnIndex >= ExcelPackage.MaxColumns Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex))
            If rows > ExcelPackage.MaxRows - rowIndex Then Throw New ArgumentOutOfRangeException(NameOf(rows))
            If columns > ExcelPackage.MaxColumns - columnIndex Then Throw New ArgumentOutOfRangeException(NameOf(columns))

            Dim sheet = Me.Workbook.Worksheets(sheetName)
            If sheet Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            Dim range = sheet.Cells(rowIndex + 1, columnIndex + 1, rowIndex + rows, columnIndex + columns)
            If Not Me.LoadOptions.AllowKnownStructuralReferenceDifferences Then
                ' Limit the check to tables intersecting the strip of cells that would move.
                Dim affected = If(vertical,
                    New ExcelAddressBase(range.Start.Row, range.Start.Column, ExcelPackage.MaxRows, range.End.Column),
                    New ExcelAddressBase(range.Start.Row, range.Start.Column, range.End.Row, ExcelPackage.MaxColumns))
                If sheet.Tables.Any(Function(table) table.Address.Start.Row <= affected.End.Row AndAlso
                    table.Address.End.Row >= affected.Start.Row AndAlso table.Address.Start.Column <= affected.End.Column AndAlso
                    table.Address.End.Column >= affected.Start.Column) Then
                    RejectStructuralReferenceDifference("the cell shift can change a table and leave its filter range outdated")
                End If
            End If
            ValidateStructuralReferenceCompatibility(sheet, If(vertical, rowIndex, columnIndex), vertical, inserting)
            Return range
        End Function

        Private Shared Function IsStructuralCellCollision(failure As InvalidOperationException) As Boolean
            Return failure.Message.IndexOf("collide with", StringComparison.OrdinalIgnoreCase) >= 0
        End Function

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
        ''' <param name="disableCalculationEngine">Whether the calculation engine is disabled.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(file As String, mode As OpenMode, [readOnly] As Boolean, passwordForOpening As String, disableInitialCalculation As Boolean, disableCalculationEngine As Boolean)
            MyBase.New(file, mode, Not disableInitialCalculation, disableCalculationEngine, [readOnly], passwordForOpening)
            ValidateLicenseContext(Me)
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
            ValidateLicenseContext(Me)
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
            MyBase.New(file, mode, True, False, [readOnly], passwordForOpening)
            ValidateLicenseContext(Me)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As Byte(), passwordForOpening As String)
            MyBase.New(data, True, False, passwordForOpening)
            ValidateLicenseContext(Me)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        ''' <param name="disableInitialCalculation">Whether calculation is disabled while the workbook is loaded.</param>
        ''' <param name="disableCalculationEngine">Whether the calculation engine is disabled.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As Byte(), passwordForOpening As String, disableInitialCalculation As Boolean, disableCalculationEngine As Boolean)
            MyBase.New(data, Not disableInitialCalculation, disableCalculationEngine, passwordForOpening)
            ValidateLicenseContext(Me)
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
            MyBase.New(data, Not disableInitialCalculation, False, passwordForOpening)
            ValidateLicenseContext(Me)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As System.IO.Stream, passwordForOpening As String)
            MyBase.New(data, True, False, passwordForOpening)
            ValidateLicenseContext(Me)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        ''' <param name="disableInitialCalculation">Whether calculation is disabled while the workbook is loaded.</param>
        ''' <param name="disableCalculationEngine">Whether the calculation engine is disabled.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As System.IO.Stream, passwordForOpening As String, disableInitialCalculation As Boolean, disableCalculationEngine As Boolean)
            MyBase.New(data, Not disableInitialCalculation, disableCalculationEngine, passwordForOpening)
            ValidateLicenseContext(Me)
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
            MyBase.New(data, Not disableInitialCalculation, False, passwordForOpening)
            ValidateLicenseContext(Me)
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
        ''' Creates a new instance for accessing Excel workbooks (still requires creating or loading of a workbook).
        ''' </summary>
        ''' <param name="passwordForOpeningOnNextTime">Pre-define encryption password on future save actions</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(passwordForOpeningOnNextTime As String)
            MyBase.New(False, True, True, passwordForOpeningOnNextTime)
            ValidateLicenseContext(Me)
        End Sub

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property EngineName As String
            Get
                Return "Epplus (Polyform license edition)"
            End Get
        End Property

        ''' <summary>
        ''' The license context for Epplus (see its polyform license).
        ''' </summary>
        ''' <remarks>https://epplussoftware.com/en/LicenseOverview/LicenseFAQ</remarks>
        ''' <returns>The license context.</returns>
        Public Shared Property LicenseContext As EpplusLicenseActivator?
            Get
                If OfficeOpenXml.ExcelPackage.License.LicenseType Is Nothing Then
                    Return Nothing
                End If
                Select Case OfficeOpenXml.ExcelPackage.License.LicenseType.Value
                    Case OfficeOpenXml.EPPlusLicenseType.Commercial
                        Return New EpplusLicenseActivator(OfficeOpenXml.ExcelPackage.License.LicenseType.Value, OfficeOpenXml.ExcelPackage.License.LicenseKey)
                    Case OfficeOpenXml.EPPlusLicenseType.NonCommercialOrganization, OfficeOpenXml.EPPlusLicenseType.NonCommercialPersonal
                        Return New EpplusLicenseActivator(OfficeOpenXml.ExcelPackage.License.LicenseType.Value, OfficeOpenXml.ExcelPackage.License.LegalName)
                    Case Else
                        Throw New NotImplementedException("Unsupported license type: " & OfficeOpenXml.ExcelPackage.License.LicenseType.Value.ToString())
                End Select
            End Get
            Set(value As EpplusLicenseActivator?)
                If value.HasValue = False Then Throw New ArgumentNullException(NameOf(value), "License must be specified")
                If value.Value.KeyOrName = Nothing Then Throw New ArgumentNullException(NameOf(value), "License must be specified with license key or licensor name")
                Select Case value.Value.LicenseType
                    Case EPPlusLicenseType.Commercial
                        OfficeOpenXml.ExcelPackage.License.SetCommercial(value.Value.KeyOrName)
                    Case EPPlusLicenseType.NonCommercialOrganization
                        OfficeOpenXml.ExcelPackage.License.SetNonCommercialOrganization(value.Value.KeyOrName)
                    Case EPPlusLicenseType.NonCommercialPersonal
                        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal(value.Value.KeyOrName)
                    Case Else
                        Throw New NotImplementedException("Unsupported license type: " & value.Value.LicenseType.ToString())
                End Select
            End Set
        End Property

        ''' <summary>
        ''' Stores EPPlus license activation data.
        ''' </summary>
        Public Structure EpplusLicenseActivator

            ''' <summary>
            ''' Creates a new EPPlus license activator.
            ''' </summary>
            ''' <param name="licenseType">EPPlus license type to activate</param>
            ''' <param name="licenseKeyOrLegalName">License key for commercial use or personal/organisation name for non-commercial use</param>
            Public Sub New(licenseType As OfficeOpenXml.EPPlusLicenseType, licenseKeyOrLegalName As String)
                Me.LicenseType = licenseType
                Me.KeyOrName = licenseKeyOrLegalName
            End Sub

            ''' <summary>
            ''' Gets or sets the EPPlus license type to activate.
            ''' </summary>
            ''' <value>The configured license type.</value>
            Public Property LicenseType As OfficeOpenXml.EPPlusLicenseType

            ''' <summary>
            ''' License key for commercial use or personal/organisation name for non-commercial use.
            ''' </summary>
            ''' <returns>The name.</returns>
            Public Property KeyOrName As String

        End Structure

        Private Shared Sub ValidateLicenseContext(instance As EpplusPolyformExcelDataOperations)
            If LicenseContext.HasValue = False Then
                Throw New System.ComponentModel.LicenseException(GetType(EpplusPolyformExcelDataOperations), instance, NameOf(LicenseContext) & " must be assigned before creating instances")
            End If
        End Sub

        Private _WorkbookPackage As OfficeOpenXml.ExcelPackage
        ''' <summary>
        ''' Gets the underlying EPPlus workbook package.
        ''' </summary>
        ''' <value>The underlying workbook package.</value>
        Public ReadOnly Property WorkbookPackage As OfficeOpenXml.ExcelPackage
            Get
                ValidateLicenseContext(Me)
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
        Public ReadOnly Property Workbook As OfficeOpenXml.ExcelWorkbook
            Get
                ValidateLicenseContext(Me)
                If Me._WorkbookPackage Is Nothing Then
                    Throw New InvalidOperationException("Workbook has already been closed")
                End If
                Return Me._WorkbookPackage.Workbook
            End Get
        End Property

        'Public ReadOnly Property DrawingsCount As Integer
        '    Get
        '        Return Me.Workbook.Worksheets
        '        Return OfficeOpenXml.Drawing.ExcelPicture
        '    End Get
        'End Property
        '
        'Public ReadOnly Property Drawings As OfficeOpenXml.Drawing.ExcelPicture

#Disable Warning CA1822 ' Member als statisch markieren
        Private Sub ResetCellValueFromFormulaCellInWholeWorkbook()
            _discardSavedChartCaches = True
        End Sub

        ''' <summary>
        ''' NOT AVAILABLE, but implemented as stub method for SharedCode compatibility: Has the specified cell got a formula without a calculated value.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        ''' <returns><see langword="True"/> if a formula cell has no cached calculated value; otherwise, <see langword="False"/>.</returns>
        Public Function IsMissingCalculatedCellValueFromFormulaCell(cell As ExcelCell) As Boolean
            Return False
        End Function

        ''' <summary>
        ''' NOT AVAILABLE, but implemented as stub method for SharedCode compatibility: Has the specified cell got a formula without a calculated value.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        ''' <returns><see langword="True"/> if a formula cell has no cached calculated value; otherwise, <see langword="False"/>.</returns>
        Public Function IsMissingCalculatedCellValueFromFormulaCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            Return False
        End Function
#Enable Warning CA1822 ' Member als statisch markieren

        Private Const SupportsArrayFormulaCalculation As Boolean = True

        ''' <inheritdoc/>
        Public Overrides Function HasMissingCachedFormulaResult(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            If String.IsNullOrEmpty(sheetName) Then Throw New ArgumentNullException(NameOf(sheetName))
            If rowIndex < 0 OrElse rowIndex >= 1048576 Then Throw New ArgumentOutOfRangeException(NameOf(rowIndex))
            If columnIndex < 0 OrElse columnIndex >= 16384 Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex))
            Dim worksheet = Workbook.Worksheets(sheetName)
            If worksheet Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(sheetName), "Sheet not found: " & sheetName)
            Dim target = worksheet.Cells(rowIndex + 1, columnIndex + 1)
            Return Not String.IsNullOrEmpty(target.Formula) AndAlso target.Value Is Nothing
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
            'Me.Workbook.Worksheets(sheetName).Select()
            Me.Workbook.Worksheets(RequestedSheetIndex).Select()
            If Me.SelectedSheetName <> sheetName Then
                Throw New InvalidOperationException("Sheet selection requested for """ & sheetName & """, but after selection the active tab was """ & Workbook.Worksheets(Me.Workbook.View.ActiveTab).Name & """")
            End If
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub SelectSheet(sheetIndex As Integer)
            Me.SelectSheet(Me.SheetNames(sheetIndex))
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
        Private Shared Function ExcelColorToCssHex(color As OfficeOpenXml.Style.ExcelColor,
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

            ' 2) Theme + Tint
            If color.Theme.HasValue Then
                Dim ThemeMappedToIndex = MapThemeToIndex(color.Theme.Value)
                If ThemeMappedToIndex >= 0 Then
                    hex = themeColors(ThemeMappedToIndex)
                    If Not String.IsNullOrEmpty(hex) Then
                        If Math.Abs(color.Tint) > Double.Epsilon Then
                            hex = ApplyTint(hex, color.Tint)
                        End If
                        'Add to cache if valid and return hex
                        If Not String.IsNullOrEmpty(ColorCacheKeyName) AndAlso Not String.IsNullOrEmpty(hex) AndAlso hex.Length = 7 AndAlso hex(0) = "#"c Then
                            cache(ColorCacheKeyName) = hex
                        End If
                        Return hex
                    End If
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
        Private Shared Function BuildColorCacheKey(color As OfficeOpenXml.Style.ExcelColor) As String
            If color Is Nothing Then Return Nothing

            If Not String.IsNullOrEmpty(color.Rgb) Then
                Return "rgb:" & color.Rgb & ":" & Convert.ToString(color.Tint, Globalization.CultureInfo.InvariantCulture)
            End If

            If color.Theme.HasValue Then
                Dim idx = MapThemeToIndex(color.Theme.Value)
                If idx >= 0 Then
                    Dim tintStr = color.Tint.ToString(CultureInfo.InvariantCulture)
                    Return "theme:" & idx.ToString(CultureInfo.InvariantCulture) & ":" & tintStr
                End If
            End If

            If color.Indexed <> 0 Then
                Return "idx:" & color.Indexed.ToString(CultureInfo.InvariantCulture)
            End If

            ' Kein stabiler Key
            Return Nothing
        End Function

        ''' <summary>
        ''' Enum→Index-Mapping für Default-Theme (0..11) ---.
        ''' </summary>
        ''' <param name="theme"></param>
        ''' <returns></returns>
        Private Shared Function MapThemeToIndex(theme As eThemeSchemeColor) As Integer
            Select Case theme
                Case eThemeSchemeColor.Background1 : Return 0
                Case eThemeSchemeColor.Text1 : Return 1
                Case eThemeSchemeColor.Background2 : Return 2
                Case eThemeSchemeColor.Text2 : Return 3
                Case eThemeSchemeColor.Accent1 : Return 4
                Case eThemeSchemeColor.Accent2 : Return 5
                Case eThemeSchemeColor.Accent3 : Return 6
                Case eThemeSchemeColor.Accent4 : Return 7
                Case eThemeSchemeColor.Accent5 : Return 8
                Case eThemeSchemeColor.Accent6 : Return 9
                Case eThemeSchemeColor.Hyperlink : Return 10
                Case eThemeSchemeColor.FollowedHyperlink : Return 11
                Case Else : Return -1
            End Select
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
            Dim themeColors = ReadThemeColorPalette(ws.Workbook.ThemeManager.CurrentTheme?.ThemeXml)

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
            Implements OfficeOpenXml.FormulaParsing.Logging.IFormulaParserLogger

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
                Me.FullLog.AppendLine("WARNING at " & context.Parser.ToString & ": " & message)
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
