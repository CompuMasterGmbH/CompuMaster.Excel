Option Strict On
Option Explicit On

Imports System.ComponentModel
Imports System.Text
Imports Spire.Xls

Namespace ExcelOps

    ''' <summary>
    ''' An Excel operations engine based on Spire.Xls.
    ''' </summary>
    ''' <remarks>
    ''' Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/ 
    ''' </remarks>
    Public Class SpireXlsDataOperations
        Inherits ExcelDataOperationsBase

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property DefaultCalculationOptions As ExcelEngineDefaultOptions
            Get
                Return New ExcelEngineDefaultOptions(False, False)
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property AutomaticallyUpdatesFormulasAndReferencesForStructuralChanges As Boolean
            Get
                Return True
            End Get
        End Property

        ''' <summary>
        ''' Creates or opens a workbook (reminder: set System.Threading.Thread.CurrentThread.CurrentCulture as required BEFORE creating the instance to ensure the engine uses the correct culture later on).
        ''' </summary>
        ''' <param name="file">Path to a file which shall be loaded or null if a new workbook shall be created</param>
        ''' <param name="mode">Open an existing file or (re)create a new file</param>
        ''' <param name="options">File and engine options</param>
        Public Sub New(file As String, mode As OpenMode, options As ExcelDataOperationsOptions)
            MyBase.New(file, mode, options)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="options">File and engine options</param>
        Public Sub New(data As Byte(), options As ExcelDataOperationsOptions)
            MyBase.New(data, options)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="options">File and engine options</param>
        Public Sub New(data As System.IO.Stream, options As ExcelDataOperationsOptions)
            MyBase.New(data, options)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <summary>
        ''' Creates a new excel engine instance (reminder: set System.Threading.Thread.CurrentThread.CurrentCulture as required BEFORE creating the instance to ensure the engine uses the correct culture later on).
        ''' </summary>
        ''' <param name="file">Workbook file.</param>
        ''' <param name="mode">Mode used to open the workbook.</param>
        ''' <param name="readOnly">Whether the workbook is opened read-only.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        ''' <param name="disableInitialCalculation">Whether calculation is disabled while the workbook is loaded.</param>
        ''' <param name="disableCalculationEngine">Whether the calculation engine is disabled.</param>
        ''' <remarks>Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/</remarks>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(file As String, mode As OpenMode, [readOnly] As Boolean, passwordForOpening As String, disableInitialCalculation As Boolean, disableCalculationEngine As Boolean)
            MyBase.New(file, mode, Not disableInitialCalculation, disableCalculationEngine, [readOnly], passwordForOpening)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <summary>
        ''' Creates a new excel engine instance (reminder: set System.Threading.Thread.CurrentThread.CurrentCulture as required BEFORE creating the instance to ensure the engine uses the correct culture later on).
        ''' </summary>
        ''' <param name="file">Workbook file.</param>
        ''' <param name="mode">Mode used to open the workbook.</param>
        ''' <param name="readOnly">Whether the workbook is opened read-only.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        ''' <remarks>Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/</remarks>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(file As String, mode As OpenMode, [readOnly] As Boolean, passwordForOpening As String)
            MyBase.New(file, mode, True, False, [readOnly], passwordForOpening)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <inheritdoc cref="New(Byte(), ExcelDataOperationsOptions)"/>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        Public Sub New(data As Byte(), passwordForOpening As String)
            MyBase.New(data, True, False, passwordForOpening)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <inheritdoc cref="New(Byte(), ExcelDataOperationsOptions)"/>
        ''' <param name="disableInitialCalculation">If set to true, no initial calculation of formulas is performed when opening/loading an Excel file</param>
        ''' <param name="disableCalculationEngine">If set to true, the calculation engine is disabled and no formula calculations are performed</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As Byte(), passwordForOpening As String, disableInitialCalculation As Boolean, disableCalculationEngine As Boolean)
            MyBase.New(data, Not disableInitialCalculation, disableCalculationEngine, passwordForOpening)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <inheritdoc cref="New(System.IO.Stream, ExcelDataOperationsOptions)"/>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As System.IO.Stream, passwordForOpening As String)
            MyBase.New(data, True, False, passwordForOpening)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <inheritdoc cref="New(System.IO.Stream, ExcelDataOperationsOptions)"/>
        ''' <param name="disableInitialCalculation">If set to true, no initial calculation of formulas is performed when opening/loading an Excel file</param>
        ''' <param name="disableCalculationEngine">If set to true, the calculation engine is disabled and no formula calculations are performed</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(data As System.IO.Stream, passwordForOpening As String, disableInitialCalculation As Boolean, disableCalculationEngine As Boolean)
            MyBase.New(data, Not disableInitialCalculation, disableCalculationEngine, passwordForOpening)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <summary>
        ''' Creates a new workbook or creates an uninitialized instance of this Excel engine.
        ''' </summary>
        ''' <param name="mode">Mode used to open the workbook.</param>
        Public Sub New(mode As OpenMode)
            MyBase.New(mode)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <summary>
        ''' Creates a new workbook or creates an uninitialized instance of this Excel engine.
        ''' </summary>
        ''' <param name="mode">Mode used to open the workbook.</param>
        ''' <param name="options">Options controlling the operation.</param>
        Public Sub New(mode As OpenMode, options As ExcelDataOperationsOptions)
            MyBase.New(mode, options)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <summary>
        ''' Creates a new excel engine instance (reminder: set System.Threading.Thread.CurrentThread.CurrentCulture as required BEFORE creating the instance to ensure the engine uses the correct culture later on).
        ''' </summary>
        ''' <param name="passwordForOpeningOnNextTime">Password required the next time the workbook is opened, or <see langword="Nothing"/> to remove the password.</param>
        ''' <remarks>Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/</remarks>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub New(passwordForOpeningOnNextTime As String)
            MyBase.New(True, False, True, passwordForOpeningOnNextTime)
            If AllowInstancingForNonLicencedContextForTestingPurposesOnly = False AndAlso IsLicensedContext = False Then Throw New LicenseException(GetType(Spire.License.LicenseProvider), Nothing, "Correct licensing required, see Spire.License.LicenseProvider and https://www.e-iceblue.com/")
        End Sub

        ''' <summary>
        ''' Allow instancing of engine in (OneTime)Setup methods of unit tests.
        ''' </summary>
        ''' <returns></returns>
        Friend Shared Property AllowInstancingForNonLicencedContextForTestingPurposesOnly As Boolean = False

#Disable Warning CA1822 ' Mark members as static
        ''' <summary>
        ''' Gets whether a valid Spire.Xls license is assigned.
        ''' </summary>
        ''' <returns><see langword="True"/> if the current license context permits this operation; otherwise, <see langword="False"/>.</returns>
        Public ReadOnly Property IsLicensedContext As Boolean
#Enable Warning CA1822 ' Mark members as static
            Get
                Return Utils.IsLicensedContext
            End Get
        End Property

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property EngineName As String
            Get
                Return "Spire.Xls"
            End Get
        End Property

        ''' <inheritdoc/>
        Public Overrides Sub CopySheetContentInternal(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetName As String)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If targetWorkbook.GetType IsNot GetType(Spire.Xls.Workbook) Then Throw New NotSupportedException("Excel engines must be the same for source and target workbook for copying worksheets")
            'Me.Workbook.Worksheets.Copy(sheetName, targetSheetName)
            Throw New NotSupportedException("Epplus doesn't support copying of sheets with data + formats + locks")
            Dim LastCell As ExcelCell = Me.LookupLastCell(sheetName)
            targetWorkbook.ClearSheet(targetSheetName)
            Dim CopyRange As New ExcelRange(New ExcelCell(sheetName, 1, 1, ExcelCell.ValueTypes.All), New ExcelCell(sheetName, LastCell.RowIndex + 1, LastCell.ColumnIndex + 1, ExcelCell.ValueTypes.All))
            Me.Workbook.Worksheets.Item(sheetName).Range(CopyRange.LocalAddress).Copy(CType(targetWorkbook, SpireXlsDataOperations).Workbook.Worksheets.Item(targetSheetName).Range(CopyRange.LocalAddress))
            'Me.Workbook.Worksheets.Item(sheetName).Cells.Copy(CType(targetWorkbook, EpplusExcelDataOperations).Workbook.Worksheets.Item(targetSheetName).Cells)
        End Sub

        ''' <summary>
        ''' Saves workbook with its sheets to HTML (including images as HTML inline data).
        ''' </summary>
        ''' <param name="fileName">Path of the target HTML file.</param>
        ''' <param name="skipHiddenSheets">Whether hidden worksheets are excluded.</param>
        ''' <remarks>Supported on Windows platforms only, e.g. Linux is known to throw TypeInitializationExceptions</remarks>
        Public Sub SaveToHtml(fileName As String, skipHiddenSheets As Boolean)
            Me._Workbook.SaveToHtml(fileName, skipHiddenSheets)
        End Sub

        ''' <summary>
        ''' Saves worksheet to HTML (including images as HTML inline data).
        ''' </summary>
        ''' <param name="worksheetName">Name of the worksheet.</param>
        ''' <param name="fileName">Path of the target HTML file.</param>
        ''' <remarks>Supported on Windows platforms only, e.g. Linux is known to throw TypeInitializationExceptions</remarks>
        Public Sub SaveWorksheetToHtml(worksheetName As String, fileName As String)
            Dim Options As New Core.Spreadsheet.HTMLOptions With {
                .ImageEmbedded = True,
                .IsFixedTableColWidth = False,
                .StyleDefine = Core.Spreadsheet.HTMLOptions.StyleDefineType.Head,
                .TextMode = Core.Spreadsheet.HTMLOptions.GetText.NumberText
            }
            Dim Worksheet As Worksheet = Me._Workbook.Worksheets()(worksheetName)
            Worksheet.SaveToHtml(fileName, Options)
        End Sub

        ''' <summary>
        ''' Saves worksheet to HTML (including images as HTML inline data).
        ''' </summary>
        ''' <param name="worksheetName">Name of the worksheet.</param>
        ''' <param name="stream">Stream receiving the generated HTML.</param>
        ''' <remarks>Supported on Windows platforms only, e.g. Linux is known to throw TypeInitializationExceptions</remarks>
        Public Sub SaveWorksheetToHtml(worksheetName As String, stream As System.IO.Stream)
            Dim Options As New Core.Spreadsheet.HTMLOptions With {
                .ImageEmbedded = True,
                .IsFixedTableColWidth = False,
                .StyleDefine = Core.Spreadsheet.HTMLOptions.StyleDefineType.Head,
                .TextMode = Core.Spreadsheet.HTMLOptions.GetText.NumberText
            }
            Dim Worksheet As Worksheet = Me._Workbook.Worksheets()(worksheetName)
            Worksheet.SaveToHtml(stream, Options)
        End Sub

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property SupportsHtmlExport As Boolean
            Get
                Return False
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides Sub ExportSheetToHtmlInternal(worksheetName As String, sb As StringBuilder, options As HtmlSheetExportOptions)
            Throw New NotSupportedException(EngineName & " does not support ExcelOps HTML export.")
        End Sub

    End Class

End Namespace
