Option Explicit On
Option Strict On

Imports System.Globalization
Imports System.IO
Imports System.Text

Namespace ExcelOps

    ''' <summary>
    ''' Provides the base implementation for the common API of the Excel engines.
    ''' </summary>
    Public Class ExcelDataOperationsOptions

        ''' <inheritdoc cref="New(WriteProtectionMode, String, Boolean?, Boolean?, Boolean?)"/>
        Public Sub New(fileProtection As WriteProtectionMode)
            Me.FileWriteProtection = fileProtection
        End Sub

        ''' <inheritdoc cref="New(WriteProtectionMode, String, Boolean?, Boolean?, Boolean?)"/>
        Public Sub New(fileProtection As WriteProtectionMode, passwordForOpening As String)
            Me.FileWriteProtection = fileProtection
            Me.PasswordForOpening = passwordForOpening
        End Sub

        ''' <summary>
        ''' Creates a new options instance.
        ''' </summary>
        ''' <param name="passwordForOpening">Password for opening protected Excel files</param>
        Public Sub New(passwordForOpening As String)
            Me.PasswordForOpening = passwordForOpening
        End Sub

        ''' <summary>
        ''' Creates a new options instance.
        ''' </summary>
        ''' <param name="passwordForOpening">Password for opening protected Excel files</param>
        ''' <param name="disableInitialCalculation">If set to true, no initial calculation of formulas is performed when opening/loading an Excel file</param>
        ''' <param name="disableCalculationEngine">If set to true, the calculation engine is disabled and no formula calculations are performed</param>
        ''' <param name="disableAutoCalculation">Whether automatic calculation is disabled.</param>
        Public Sub New(passwordForOpening As String, disableInitialCalculation As Boolean?, disableAutoCalculation As Boolean?, disableCalculationEngine As Boolean?)
            Me.PasswordForOpening = passwordForOpening
            Me.DisableInitialCalculation = disableInitialCalculation
            Me.DisableAutoCalculationInWorkbook = disableAutoCalculation
            Me.DisableCalculationEngine = disableCalculationEngine
        End Sub

        ''' <summary>
        ''' Creates a new options instance.
        ''' </summary>
        ''' <param name="passwordForOpening">Password for opening protected Excel files</param>
        ''' <param name="disableInitialCalculation">If set to true, no initial calculation of formulas is performed when opening/loading an Excel file</param>
        ''' <param name="disableCalculationEngine">If set to true, the calculation engine is disabled and no formula calculations are performed</param>
        ''' <param name="fileProtection">Workbook file protection settings.</param>
        ''' <param name="disableAutoCalculation">Whether automatic calculation is disabled.</param>
        Public Sub New(fileProtection As WriteProtectionMode, passwordForOpening As String, disableInitialCalculation As Boolean?, disableAutoCalculation As Boolean?, disableCalculationEngine As Boolean?)
            Me.FileWriteProtection = fileProtection
            Me.PasswordForOpening = passwordForOpening
            Me.DisableInitialCalculation = disableInitialCalculation
            Me.DisableAutoCalculationInWorkbook = disableAutoCalculation
            Me.DisableCalculationEngine = disableCalculationEngine
        End Sub

        ''' <summary>
        ''' Defines write protection modes for workbook files.
        ''' </summary>
        Public Enum WriteProtectionMode As Byte
            ''' <summary>
            ''' If a file path is present, ReadWrite mode is enabled, without a file path, ReadOnly mode is active.
            ''' </summary>
            DefaultBehaviourOnCreateFile = 0
            ''' <summary>
            ''' File can't be saved (saving with same file name is forbidden), but SaveAs with another file name is allowed.
            ''' </summary>
            [ReadOnly] = 1
            ''' <summary>
            ''' No limitation.
            ''' </summary>
            ReadWrite = 4
        End Enum

        ''' <summary>
        ''' Gets or sets whether write protection for this file prevents Save but still allows SaveAs.
        ''' </summary>
        ''' <returns>The write-protection behavior.</returns>
        Public Property FileWriteProtection As WriteProtectionMode = WriteProtectionMode.ReadOnly

        ''' <summary>
        ''' If set to true, the calculation engine is disabled and no formula calculations are performed, if set to false, the calculation engine is enabled, if null/not set, the engine default is used.
        ''' </summary>
        ''' <value>Whether the calculation engine is disabled.</value>
        ''' <remarks>Feature belongs to Excel engine</remarks>
        Public Property DisableCalculationEngine As Boolean?

        ''' <summary>
        ''' If set to true, no initial calculation of formulas is performed when opening/loading an Excel file, if set to false, the calculation engine is enabled, if null/not set, the engine default is used.
        ''' </summary>
        ''' <value>Whether calculation is disabled while loading the workbook.</value>
        ''' <remarks>Feature belongs to Excel engine</remarks>
        Public Property DisableInitialCalculation As Boolean?

        ''' <summary>
        ''' If set to true, automatic calculation mode is disabled in workbook (only manual calculation mode is used), if set to false, the calculation engine is enabled, if null/not set, the engine default is used.
        ''' </summary>
        ''' <value>Whether automatic workbook calculation is disabled.</value>
        ''' <remarks>Feature belongs to workbook and changes permanently the workbook's behaviour when saved</remarks>
        Public Property DisableAutoCalculationInWorkbook As Boolean?

        ''' <summary>Gets or sets whether writing cell values triggers automatic formula calculation.</summary>
        ''' <value>True to calculate after value edits when the workbook is in automatic mode.</value>
        ''' <remarks>Supported by the Open XML engine. Formula writes use their explicit calculation argument.</remarks>
        Public Property CalculateOnCellEdit As Boolean

        ''' <summary>Gets or sets the culture used to evaluate locale-sensitive formulas.</summary>
        ''' <value>The evaluation culture, or <see langword="Nothing"/> to use the session default or the opening thread's culture.</value>
        ''' <remarks>
        ''' <para>The Open XML engine uses this option when it interprets number or date text, produces localized text, or sorts text. It first considers the workbook constructor argument, then this option, then <see cref="ExcelFormulaSession.DefaultFormulaEvaluationCulture"/>. If none is set, it captures <see cref="CultureInfo.CurrentCulture"/> when opening the workbook. Use <see cref="CultureInfo.InvariantCulture"/> to select invariant evaluation explicitly.</para>
        ''' <para>Formula syntax covers function names, argument separators and numeric literals. Supply invariant formula syntax such as <c>SUM(1.5,2)</c> when writing formulas. Open XML also stores formulas in invariant syntax. The Microsoft Excel, EPPlus and Spire adapters use their own calculation settings.</para>
        ''' </remarks>
        ''' <example><c>TRUE&amp;1.5</c> returns <c>WAHR1,5</c> with <c>de-DE</c> and <c>TRUE1.5</c> with the invariant culture.</example>
        Public Property FormulaEvaluationCulture As CultureInfo

        ''' <inheritdoc cref="FormulaEvaluationCulture"/>
        <Obsolete("Use FormulaEvaluationCulture to set the culture for locale-sensitive formula evaluation.")>
        Public Property FormulaCulture As CultureInfo
            Get
                Return FormulaEvaluationCulture
            End Get
            Set(value As CultureInfo)
                FormulaEvaluationCulture = value
            End Set
        End Property

        ''' <summary>Gets or sets the clock used for date and time formulas.</summary>
        ''' <value>A provider of local wall-clock time, or Nothing to use the system clock.</value>
        ''' <remarks>
        ''' The Open XML engine samples the initiating workbook's clock once per calculation pass that uses it.
        ''' The clock must return synchronously without calling or waiting for workbook or formula session operations.
        ''' </remarks>
        Public Property FormulaLocalClock As Func(Of DateTime)

        ''' <summary>Gets or sets the session used for application-registered formula functions.</summary>
        ''' <value>The session, or Nothing for a workbook without a formula session.</value>
        ''' <remarks>Supported by the Open XML engine.</remarks>
        Public Property FormulaSession As ExcelFormulaSession

        ''' <summary>Gets or sets the local COM servers that Open XML may activate for RTD formulas.</summary>
        ''' <value>The allowed case-insensitive server ProgIDs. Nothing or an empty collection disables native activation.</value>
        ''' <remarks>Supported on Windows. Configure this list before opening the workbook. Application-registered RTD providers take precedence.</remarks>
        Public Property AllowedNativeRtdProgIds As IReadOnlyCollection(Of String)

        ''' <summary>Gets or sets the workbook name used to resolve references within the formula session.</summary>
        ''' <value>An explicit name, or Nothing to use the file name of a path-backed workbook.</value>
        ''' <remarks>A name is required when a workbook without a file path is opened in a session.</remarks>
        Public Property FormulaWorkbookName As String

        ''' <summary>
        ''' Password for opening protected Excel files.
        ''' </summary>
        ''' <returns>The password required to open the workbook, or <see langword="Nothing"/> when no password is configured.</returns>
        Public Property PasswordForOpening As String

        ''' <summary>Gets or sets the certificate used to open certificate-encrypted Open XML workbooks.</summary>
        ''' <remarks>Supply an X.509 certificate with its RSA private key. The caller owns the certificate. The engine uses the private key only during opening.</remarks>
        Public Property OpenXmlCertificateForOpening As System.Security.Cryptography.X509Certificates.X509Certificate2

        ''' <summary>Gets or sets the trusted provider used to open matching Office extensible encryption containers.</summary>
        ''' <remarks>The engine invokes the provider only when its identifier matches the workbook header.</remarks>
        Public Property OpenXmlExtensibleEncryptionProvider As IOpenXmlExtensibleEncryptionProvider

        ''' <summary>Gets or sets the language of Excel XML Spreadsheet header and footer codes.</summary>
        ''' <value>Use a German culture for localized German codes, or <see langword="Nothing"/> for invariant Excel codes.</value>
        ''' <remarks>This setting is independent of worksheet formula and value conversion cultures. It only affects Excel 2002/2003 XML imports.</remarks>
        Public Property OpenXmlLegacyHeaderFooterCulture As CultureInfo

        ''' <summary>Gets or sets the resource limits used when opening an Open XML workbook.</summary>
        ''' <value>The limits, or <see langword="Nothing"/> to use <see cref="OpenXmlPackageLoadLimits.Default"/>.</value>
        ''' <remarks>The Open XML engine applies these limits to file paths, byte arrays and streams.</remarks>
        Public Property OpenXmlPackageLoadLimits As OpenXmlPackageLoadLimits

        ''' <summary>Gets or sets the extension policy for creating and saving Open XML workbooks.</summary>
        ''' <value>The permitted output extensions, or <see langword="Nothing"/> to use the standard Office profile.</value>
        ''' <remarks>Set this option before opening or creating a workbook. The Open XML engine detects input package types from their contents.</remarks>
        Public Property OpenXmlWorkbookFileFormats As OpenXmlWorkbookFileFormats = Global.CompuMaster.Excel.ExcelOps.OpenXmlWorkbookFileFormats.Office

        ''' <summary>Allows structural edits with known differences from Microsoft Excel.</summary>
        ''' <value>True to run an engine's existing implementation despite a detected Excel compatibility limitation. The default is false.</value>
        ''' <remarks>
        ''' EPPlus, Spire and Open XML engines throw <see cref="StructuralReferenceCompatibilityException"/> for documented differences when this option is disabled.
        ''' The option applies to operations supported by the engine and retains the requested formula and reference update mode.
        ''' </remarks>
        Public Property AllowKnownStructuralReferenceDifferences As Boolean

        ''' <summary>Gets or sets the PNG encoder for the Open XML engine's image-returning chart exports.</summary>
        ''' <value>An encoder that supports PNG, or <see langword="Nothing"/> to leave the legacy image export unavailable for charts.</value>
        ''' <remarks>Set this option before opening or creating the workbook. The image-returning methods support Windows.
        ''' The encoded chart export methods accept their encoder through <see cref="ChartExportOptions.RasterEncoder"/>.</remarks>
        Public Property LegacyChartRasterEncoder As IChartRasterEncoder

        ''' <summary>
        ''' Creates a clone of this options instance.
        ''' </summary>
        ''' <returns></returns>
        Private Function Clone() As ExcelDataOperationsOptions
            Return New ExcelDataOperationsOptions(PasswordForOpening, DisableInitialCalculation, DisableAutoCalculationInWorkbook, DisableCalculationEngine) With {
                .FileWriteProtection = Me.FileWriteProtection,
                .CalculateOnCellEdit = Me.CalculateOnCellEdit,
                .FormulaEvaluationCulture = Me.FormulaEvaluationCulture,
                .FormulaLocalClock = Me.FormulaLocalClock,
                .FormulaSession = Me.FormulaSession,
                .OpenXmlPackageLoadLimits = Me.OpenXmlPackageLoadLimits,
                .OpenXmlWorkbookFileFormats = Me.OpenXmlWorkbookFileFormats,
                .OpenXmlCertificateForOpening = Me.OpenXmlCertificateForOpening,
                .OpenXmlExtensibleEncryptionProvider = Me.OpenXmlExtensibleEncryptionProvider,
                .OpenXmlLegacyHeaderFooterCulture = Me.OpenXmlLegacyHeaderFooterCulture,
                .AllowedNativeRtdProgIds = Me.AllowedNativeRtdProgIds?.ToArray(),
                .FormulaWorkbookName = Me.FormulaWorkbookName,
                .AllowKnownStructuralReferenceDifferences = Me.AllowKnownStructuralReferenceDifferences,
                .LegacyChartRasterEncoder = Me.LegacyChartRasterEncoder
            }
        End Function

        ''' <summary>
        ''' Applies default options from engine if not set and validate the resulting combination (creates a clone of this options instance, doesn't change the current instance).
        ''' </summary>
        ''' <param name="calculationDefaultOptions">Default calculation options from engine</param>
        ''' <returns>Validated options instance</returns>
        Public Function ApplyDefaultsFromEngineAndValidate(calculationDefaultOptions As ExcelEngineDefaultOptions) As ExcelDataOperationsOptions
            Dim Result = Me.Clone
            If Result.DisableCalculationEngine.HasValue = False Then
                Result.DisableCalculationEngine = calculationDefaultOptions.DisableCalculationEngine
            End If
            If Result.DisableInitialCalculation.HasValue = False Then
                Result.DisableInitialCalculation = calculationDefaultOptions.DisableInitialCalculation
            End If
            Return Result
        End Function

    End Class

End Namespace
