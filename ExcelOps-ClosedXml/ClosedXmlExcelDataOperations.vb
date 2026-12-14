Imports System.IO
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports ClosedXML.Excel

Namespace ExcelOps

    ''' <summary>Reads, edits, and exports Excel workbooks using ClosedXML.</summary>
    ''' <remarks>Structural row, column, and cell changes use ClosedXML's native reference updates.</remarks>
    Public NotInheritable Partial Class ClosedXmlExcelDataOperations
        Inherits ExcelDataOperationsBase
        Implements IDisposable

        Private _workbook As XLWorkbook
        Private _package As MemoryStream
        ' ClosedXML can normalize custom property types during SaveAs. Keep their original XLSX markup.
        Private _customProperties As XlsxCustomProperties
        Private _workbookFilePath As String
        Private _hasVbaProject As Boolean
        Private ReadOnly _chartSheetNames As New List(Of String)
        Private ReadOnly _tabs As New List(Of String)
        Private ReadOnly _worksheetsWithCharts As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

        ''' <summary>Opens or creates a ClosedXML workbook.</summary>
        ''' <param name="file">Source path or intended path for a new workbook.</param>
        ''' <param name="mode">Mode used to open or create the workbook.</param>
        ''' <param name="options">File and engine options.</param>
        Public Sub New(file As String, mode As OpenMode, options As ExcelDataOperationsOptions)
            MyBase.New(options)
            Try
                ExecuteOpenModeActions(If(String.IsNullOrEmpty(file), Nothing, Path.GetFullPath(file)), mode, LoadOptions)
                ApplyCalculationMode()
            Catch
                Close()
                Throw
            End Try
        End Sub

        ''' <summary>Opens a ClosedXML workbook from bytes.</summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="options">File and engine options.</param>
        Public Sub New(data As Byte(), options As ExcelDataOperationsOptions)
            MyBase.New(options)
            Try
                LoadAndInitializeWorkbookFile(data, LoadOptions)
                ApplyCalculationMode()
            Catch
                Close()
                Throw
            End Try
        End Sub

        ''' <summary>Opens a ClosedXML workbook from a stream.</summary>
        ''' <param name="data">Stream positioned at the start of the workbook. The caller retains ownership.</param>
        ''' <param name="options">File and engine options.</param>
        Public Sub New(data As Stream, options As ExcelDataOperationsOptions)
            MyBase.New(options)
            Try
                LoadAndInitializeWorkbookFile(data, LoadOptions)
                ApplyCalculationMode()
            Catch
                Close()
                Throw
            End Try
        End Sub

        Private ReadOnly Property Workbook As XLWorkbook
            Get
                If _workbook Is Nothing Then Throw New InvalidOperationException("The ClosedXML workbook is closed or uninitialized.")
                Return _workbook
            End Get
        End Property

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property EngineName As String
            Get
                Return "ClosedXML"
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property DefaultCalculationOptions As ExcelEngineDefaultOptions
            Get
                Return New ExcelEngineDefaultOptions(disableInitialCalculation:=True, disableCalculationEngine:=False)
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property AutomaticallyUpdatesFormulasAndReferencesForStructuralChanges As Boolean
            Get
                Return True
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides Sub ValidateLoadOptions(options As ExcelDataOperationsOptions)
            If Not String.IsNullOrEmpty(options.PasswordForOpening) OrElse options.OpenXmlCertificateForOpening IsNot Nothing OrElse
                options.OpenXmlExtensibleEncryptionProvider IsNot Nothing Then
                Throw Unsupported("opening encrypted workbooks")
            End If
            If options.FormulaSession IsNot Nothing OrElse options.FormulaWorkbookName IsNot Nothing OrElse
                options.FormulaEvaluationCulture IsNot Nothing OrElse options.FormulaLocalClock IsNot Nothing OrElse
                options.AllowedNativeRtdProgIds IsNot Nothing Then
                Throw Unsupported("custom formula evaluation settings")
            End If
            If options.OpenXmlPackageLoadLimits IsNot Nothing Then Throw Unsupported("Open XML engine package load limits")
            If options.DisableCalculationEngine.GetValueOrDefault() AndAlso Not options.DisableInitialCalculation.GetValueOrDefault() Then
                Throw New ArgumentException("Initial calculation requires the calculation engine.", NameOf(options))
            End If
        End Sub

        Private Sub ApplyCalculationMode()
            If _workbook Is Nothing OrElse Not LoadOptions.DisableAutoCalculationInWorkbook.HasValue Then Return
            AutoCalculationEnabledWorkbookSetting = Not LoadOptions.DisableAutoCalculationInWorkbook.Value
        End Sub

        ''' <inheritdoc/>
        Public Overrides Property AutoCalculationEnabledWorkbookSetting As Boolean
            Get
                If _workbook Is Nothing Then Return MyBase.AutoCalculationEnabledWorkbookSetting
                Return _workbook.CalculateMode <> XLCalculateMode.Manual
            End Get
            Set(value As Boolean)
                If _workbook IsNot Nothing Then _workbook.CalculateMode = If(value, XLCalculateMode.Auto, XLCalculateMode.Manual)
            End Set
        End Property

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property IsClosed As Boolean
            Get
                Return _workbook Is Nothing
            End Get
        End Property

        ''' <inheritdoc/>
        Public Overrides Sub Close()
            _workbook?.Dispose()
            _workbook = Nothing
            _package?.Dispose()
            _package = Nothing
            _customProperties = Nothing
            _workbookFilePath = Nothing
            _hasVbaProject = False
            _chartSheetNames.Clear()
            _tabs.Clear()
            _worksheetsWithCharts.Clear()
        End Sub

        ''' <inheritdoc/>
        Public Sub Dispose() Implements IDisposable.Dispose
            Close()
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub CloseExcelAppInstance()
            ' ClosedXML does not start an Excel process.
        End Sub

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property WorkbookFilePath As String
            Get
                Return _workbookFilePath
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides Sub CreateWorkbook()
            _workbook = New XLWorkbook()
            _workbook.AddWorksheet("Sheet1")
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub LoadWorkbook(file As FileInfo)
            Select Case file.Extension.ToLowerInvariant()

                Case ".xlsx", ".xlsm", ".xltx", ".xltm"
                Case Else
                    Throw Unsupported("opening " & file.Extension & " files")
            End Select
            Using source = file.OpenRead()
                LoadWorkbook(source)
            End Using
            _workbookFilePath = file.FullName
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub LoadWorkbook(data As Byte())
            If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
            Using source As New MemoryStream(data, writable:=False)
                LoadWorkbook(source)
            End Using
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub LoadWorkbook(data As Stream)
            If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
            If Not String.IsNullOrEmpty(PasswordForOpening) Then Throw Unsupported("opening encrypted workbooks")
            Dim snapshot As New MemoryStream()
            Try
                data.CopyTo(snapshot)
                snapshot.Position = 0
                ' The compound-file signature identifies binary workbooks and encrypted Office packages.
                Dim compoundSignature As Byte() = {&HD0, &HCF, &H11, &HE0, &HA1, &HB1, &H1A, &HE1}
                If snapshot.Length >= compoundSignature.Length AndAlso
                    snapshot.GetBuffer().Take(compoundSignature.Length).SequenceEqual(compoundSignature) Then
                    Throw Unsupported("opening encrypted or legacy binary workbooks")
                End If
                Using document = SpreadsheetDocument.Open(snapshot, False)
                    Dim properties = document.CustomFilePropertiesPart?.Properties
                    _customProperties = If(properties Is Nothing, Nothing, XlsxCustomProperties.Load(properties.OuterXml))
                    Dim mainPart = document.WorkbookPart
                    If mainPart Is Nothing OrElse mainPart.Workbook.Sheets Is Nothing Then
                        Throw New InvalidDataException("The workbook package has no sheet collection.")
                    End If
                    _hasVbaProject = mainPart.VbaProjectPart IsNot Nothing
                    For Each sheet In mainPart.Workbook.Sheets.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Sheet)()
                        _tabs.Add(sheet.Name.Value)
                        Dim part = mainPart.GetPartById(sheet.Id.Value)
                        If TypeOf part Is ChartsheetPart Then _chartSheetNames.Add(sheet.Name.Value)
                        Dim worksheet = TryCast(part, WorksheetPart)
                        If worksheet?.DrawingsPart IsNot Nothing AndAlso worksheet.DrawingsPart.Parts.Any(
                            Function(relationship) TypeOf relationship.OpenXmlPart Is ChartPart OrElse
                                relationship.OpenXmlPart.RelationshipType.EndsWith("/chartEx", StringComparison.Ordinal)) Then
                            _worksheetsWithCharts.Add(sheet.Name.Value)
                        End If
                    Next
                End Using
                snapshot.Position = 0
                _workbook = New XLWorkbook(snapshot)
                _package = snapshot
            Catch ex As Exception When TypeOf ex Is OpenXmlPackageException OrElse TypeOf ex Is InvalidDataException OrElse TypeOf ex Is Xml.XmlException
                snapshot.Dispose()
                Throw New FileCorruptedOrInvalidFileFormatException(FilePath, ex)
            Catch
                snapshot.Dispose()
                Throw
            End Try
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub ReloadFromFileCore()
            SyncLock WorkbookSaveLock
                If String.IsNullOrEmpty(FilePath) Then Throw New InvalidOperationException("The workbook has no file path to reload.")
                Try
                    MyBase.ReloadFromFileCore()
                    ApplyCalculationMode()
                    RecalculationRequired = False
                Catch
                    Close()
                    Throw
                End Try
            End SyncLock
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub SaveCopyAsCore(filePath As String, recalculateWorkbook As Boolean?, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            If _workbookFilePath IsNot Nothing AndAlso PathEquals(filePath, _workbookFilePath) Then
                Throw New ArgumentException("The destination of a workbook copy must differ from its source.", NameOf(filePath))
            End If
            MyBase.SaveCopyAsCore(filePath, recalculateWorkbook, cachedCalculationsOption)
        End Sub

        Private Shared Function PathEquals(first As String, second As String) As Boolean
            Dim comparison = If(Path.DirectorySeparatorChar = ChrW(92), StringComparison.OrdinalIgnoreCase, StringComparison.Ordinal)
            Return String.Equals(Path.GetFullPath(first), Path.GetFullPath(second), comparison)
        End Function

        ''' <inheritdoc/>
        Protected Overrides Sub SaveInternal_ApplyCachedCalculationOption(cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            Select Case cachedCalculationsOption
                Case SaveOptionsForDisabledCalculationEngines.DefaultBehaviour, SaveOptionsForDisabledCalculationEngines.NoReset,
                    SaveOptionsForDisabledCalculationEngines.ResetCalculatedValuesForForcedCellRecalculationIfRecalculationRequired,
                    SaveOptionsForDisabledCalculationEngines.AlwaysResetCalculatedValuesForForcedCellRecalculation
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(cachedCalculationsOption))
            End Select
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub PrepareVbaForSave(destination As String)
            If String.IsNullOrEmpty(destination) Then Return
            If Me.ReadOnly AndAlso _workbookFilePath IsNot Nothing AndAlso PathEquals(destination, _workbookFilePath) Then
                Throw New FileReadOnlyException("The read-only workbook cannot be saved at its source path.")
            End If
            Select Case Path.GetExtension(destination).ToLowerInvariant()
                Case ".xlsx", ".xltx"
                    If HasVbaProject Then Throw New NotSupportedException("Remove the VBA project before saving as a macro-free workbook or template.")
                Case ".xlsm", ".xltm"
                Case Else
                    Throw Unsupported("saving " & Path.GetExtension(destination) & " files")
            End Select
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub SaveInternal(cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            If String.IsNullOrEmpty(WorkbookFilePath) Then Throw New InvalidOperationException("Use SaveAs to choose the workbook file path.")
            SaveAsInternal(WorkbookFilePath, cachedCalculationsOption)
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub SaveAsInternal(fileName As String, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            Dim documentType As SpreadsheetDocumentType
            Select Case Path.GetExtension(fileName).ToLowerInvariant()
                Case ".xlsx"
                    documentType = SpreadsheetDocumentType.Workbook
                Case ".xlsm"
                    documentType = SpreadsheetDocumentType.MacroEnabledWorkbook
                Case ".xltx"
                    documentType = SpreadsheetDocumentType.Template
                Case ".xltm"
                    documentType = SpreadsheetDocumentType.MacroEnabledTemplate
                Case Else
                    Throw Unsupported("saving " & Path.GetExtension(fileName) & " files")
            End Select

            ' ClosedXML retains its last SaveAs stream as the package source. Keep ownership of it.
            Dim snapshot As New MemoryStream()
            Try
                Workbook.SaveAs(snapshot, New Global.ClosedXML.Excel.SaveOptions With {.GenerateCalculationChain = False})
            Catch
                snapshot.Dispose()
                Throw
            End Try
            _package?.Dispose()
            _package = snapshot

            Dim folder = Path.GetDirectoryName(fileName)
            Directory.CreateDirectory(folder)
            Dim temporaryPath = Path.Combine(folder, Path.GetRandomFileName())
            Dim created = False
            Try
                Using output As New FileStream(temporaryPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None)
                    created = True
                    snapshot.WriteTo(output)
                    output.Position = 0
                    Using document = SpreadsheetDocument.Open(output, True)
                        If _customProperties IsNot Nothing Then
                            Dim part = If(document.CustomFilePropertiesPart, document.AddCustomFilePropertiesPart())
                            part.Properties = New DocumentFormat.OpenXml.CustomProperties.Properties(_customProperties.Xml)
                            part.Properties.Save()
                        End If
                        If document.DocumentType <> documentType Then document.ChangeDocumentType(documentType)
                        If cachedCalculationsOption <> SaveOptionsForDisabledCalculationEngines.AlwaysResetCalculatedValuesForForcedCellRecalculation AndAlso
                            Not (RecalculationRequired AndAlso cachedCalculationsOption = SaveOptionsForDisabledCalculationEngines.ResetCalculatedValuesForForcedCellRecalculationIfRecalculationRequired) Then
                            WriteCachedFormulaResults(document)
                        End If
                    End Using
                End Using
                If File.Exists(fileName) Then
                    File.Replace(temporaryPath, fileName, Nothing)
                Else
                    File.Move(temporaryPath, fileName)
                End If
                created = False
            Finally
                If created Then File.Delete(temporaryPath)
            End Try
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub OnSavedAs(destination As String)
            _workbookFilePath = destination
        End Sub

        ''' <inheritdoc/>
        Public Overrides ReadOnly Property HasVbaProject As Boolean
            Get
                Return _hasVbaProject
            End Get
        End Property

        ''' <inheritdoc/>
        Public Overrides Sub RemoveVbaProject()
            If Not _hasVbaProject Then Return
            _package.Position = 0
            Using document = SpreadsheetDocument.Open(_package, True)
                document.WorkbookPart.DeletePart(document.WorkbookPart.VbaProjectPart)
            End Using
            _hasVbaProject = False
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Function GetCustomPropertyNamesCore() As IReadOnlyList(Of String)
            Return If(ReadCustomProperties()?.Names(), Array.Empty(Of String)())
        End Function

        ''' <inheritdoc/>
        Protected Overrides Function GetCustomPropertyValueCore(name As String) As Object
            Return ReadCustomProperties()?.GetValue(name)
        End Function

        ''' <inheritdoc/>
        Protected Overrides Sub SetCustomPropertyValueCore(name As String, value As String)
            Dim properties = If(ReadCustomProperties(), XlsxCustomProperties.Load(Nothing))
            properties.SetValue(name, value)
            _customProperties = properties
        End Sub

        Private Function ReadCustomProperties() As XlsxCustomProperties
            If _workbook Is Nothing Then Throw New InvalidOperationException("The workbook is closed or uninitialized.")
            Return _customProperties
        End Function

        Private Shared Function Unsupported(operation As String) As NotSupportedException
            Return New NotSupportedException("ClosedXML does not support " & operation & " through ExcelOps.")
        End Function
    End Class

End Namespace
