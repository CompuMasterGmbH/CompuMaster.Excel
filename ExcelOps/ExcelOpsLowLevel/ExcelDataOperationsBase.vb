Option Explicit On
Option Strict On

Imports System.IO
Imports System.Reflection
Imports System.Text
Imports System.Threading.Tasks
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions

Namespace ExcelOps

    ''' <summary>
    ''' Provides the base implementation for the common API of the Excel engines.
    ''' </summary>
    Partial Public MustInherit Class ExcelDataOperationsBase
        Implements ILegacyCellValueReader

        ''' <summary>
        ''' Defines how an engine instance initializes its workbook.
        ''' </summary>
        Public Enum OpenMode As Byte
            ''' <summary>
            ''' Opens an existing workbook from file.
            ''' </summary>
            OpenExistingFile = 0
            ''' <summary>
            ''' Creates a new workbook.
            ''' </summary>
            CreateFile = 1
            ''' <summary>
            ''' Creates only the engine instance without explicitly creating or loading a workbook, except when an engine creates a workbook implicitly.
            ''' </summary>
            Uninitialized = 255
        End Enum

        ''' <summary>
        ''' Defines how existing cells are shifted when inserting cells.
        ''' </summary>
        Public Enum CellInsertShiftDirection As Byte
            ''' <summary>
            ''' Shift existing cells to the right.
            ''' </summary>
            ShiftCellsRight = 0
            ''' <summary>
            ''' Shift existing cells down.
            ''' </summary>
            ShiftCellsDown = 1
        End Enum

        ''' <summary>
        ''' Defines how remaining cells are shifted when removing cells.
        ''' </summary>
        Public Enum CellRemoveShiftDirection As Byte
            ''' <summary>
            ''' Shift remaining cells from the right.
            ''' </summary>
            ShiftCellsLeft = 0
            ''' <summary>
            ''' Shift remaining cells from below.
            ''' </summary>
            ShiftCellsUp = 1
        End Enum

        ''' <summary>
        ''' Creates or opens a workbook.
        ''' </summary>
        ''' <param name="file">Path to a file which shall be loaded or null if a new workbook shall be created</param>
        ''' <param name="mode">Open an existing file or (re)create a new file</param>
        ''' <param name="options">File and engine options</param>
        Protected Sub New(file As String, mode As OpenMode, options As ExcelDataOperationsOptions)
            Me.New(options)
            Me.ExecuteOpenModeActions(file, mode, options)
        End Sub

        ''' <summary>
        ''' Initializes the engine and opens or creates a workbook.
        ''' </summary>
        ''' <param name="file">Workbook file.</param>
        ''' <param name="mode">Mode used to open the workbook.</param>
        ''' <param name="options">Options controlling the operation.</param>
        Protected Sub ExecuteOpenModeActions(file As String, mode As OpenMode, options As ExcelDataOperationsOptions)
            Select Case mode
                Case OpenMode.OpenExistingFile
                    If file = Nothing Then Throw New ArgumentNullException(NameOf(file), "File path must be provided when opening an existing file")
                    If options.FileWriteProtection = ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile Then Throw New NotSupportedException("Option's WriteProtectionMode property must not be equal to " & WriteProtectionMode.DefaultBehaviourOnCreateFile.ToString)
                    Me.LoadAndInitializeWorkbookFile(file, options)
                Case OpenMode.CreateFile
                    Me.CreateAndInitializeWorkbookFile(file, options)
                    If options.FileWriteProtection = WriteProtectionMode.DefaultBehaviourOnCreateFile Then
                        Me.ReadOnly = (file = Nothing)
                    End If
                Case OpenMode.Uninitialized
                    'do nothing
                Case Else
                    Throw New NotImplementedException("OpenMode not implemented: " & mode.ToString)
            End Select
        End Sub

        ''' <summary>
        ''' Creates a new workbook or creates an uninitialized instance of this Excel engine.
        ''' </summary>
        ''' <param name="mode">Mode used to open the workbook.</param>
        Public Sub New(mode As OpenMode)
            Me.New("", OpenModeMustNotBeOpenExistingFile(mode), New ExcelDataOperationsOptions(WriteProtectionMode.DefaultBehaviourOnCreateFile))
        End Sub

        ''' <summary>
        ''' Creates a new workbook or creates an uninitialized instance of this Excel engine.
        ''' </summary>
        ''' <param name="mode">Mode used to open the workbook.</param>
        ''' <param name="options">Options controlling the operation.</param>
        Public Sub New(mode As OpenMode, options As ExcelDataOperationsOptions)
            Me.New("", OpenModeMustNotBeOpenExistingFile(mode), options)
        End Sub

        Private Shared Function OpenModeMustNotBeOpenExistingFile(mode As OpenMode) As OpenMode
            If mode = OpenMode.OpenExistingFile Then Throw New ArgumentOutOfRangeException(NameOf(mode), "Mode " & mode.ToString & " not supported for this constructor overload")
            Return mode
        End Function

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="options">File and engine options</param>
        Protected Sub New(data As Byte(), options As ExcelDataOperationsOptions)
            Me.New(options)
            Me.LoadAndInitializeWorkbookFile(data, options)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="options">File and engine options</param>
        Protected Sub New(data As System.IO.Stream, options As ExcelDataOperationsOptions)
            Me.New(options)
            Me.LoadAndInitializeWorkbookFile(data, options)
        End Sub

        ''' <summary>
        ''' Creates a new instance for accessing Excel workbooks (still requires creating or loading of a workbook).
        ''' </summary>
        ''' <param name="options">File and engine options</param>
        Protected Sub New(options As ExcelDataOperationsOptions)
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
            Dim ValidatedOptionsClone As ExcelDataOperationsOptions = options.ApplyDefaultsFromEngineAndValidate(Me.DefaultCalculationOptions)
            Me.ValidateLoadOptions(ValidatedOptionsClone)
            Me.LoadOptions = ValidatedOptionsClone
            If ValidatedOptionsClone.FormulaSession IsNot Nothing Then WorkbookSaveLock = ValidatedOptionsClone.FormulaSession.WorkbookSyncRoot
            Me.CalculationModuleDisabled = ValidatedOptionsClone.DisableCalculationEngine.Value
            Me.AutoCalculationOnLoad = Not ValidatedOptionsClone.DisableInitialCalculation.Value
            If ValidatedOptionsClone.DisableAutoCalculationInWorkbook.HasValue Then
                Me.AutoCalculationEnabledWorkbookSetting = Not ValidatedOptionsClone.DisableAutoCalculationInWorkbook.Value
            End If
            Me.ReadOnly = (ValidatedOptionsClone.FileWriteProtection = ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
            Me.PasswordForOpening = ValidatedOptionsClone.PasswordForOpening
        End Sub

        ''' <summary>
        ''' Validates load options for the current engine.
        ''' </summary>
        ''' <param name="options">Validated load options with engine defaults already applied.</param>
        ''' <remarks>
        ''' Override this method when an engine does not support one or more options accepted by the base class.
        ''' </remarks>
        Protected Overridable Sub ValidateLoadOptions(options As ExcelDataOperationsOptions)
            'nothing to do here
            'but override possible to check in engine for unsupported options (e.g. MS Excel doesn't support disabling of whole calculation module)
        End Sub

        ''' <summary>
        ''' Gets the validated load options used to initialize this engine instance.
        ''' </summary>
        ''' <value>Options used to load the workbook.</value>
        Protected ReadOnly Property LoadOptions As ExcelDataOperationsOptions

        ''' <summary>
        ''' Creates a new instance for accessing Excel workbooks (still requires creating or loading of a workbook).
        ''' </summary>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Private Sub New()
            Me.New(New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
        End Sub

        ''' <summary>
        ''' Default options for calculation behavior of the engine.
        ''' </summary>
        ''' <returns>The default calculation options.</returns>
        Protected Friend MustOverride ReadOnly Property DefaultCalculationOptions() As ExcelEngineDefaultOptions

        ''' <summary>
        ''' Defines the engine default for updating formulas and references during structural worksheet changes.
        ''' </summary>
        ''' <remarks>
        ''' Legacy overloads use this setting. An engine that supports only one mode returns that mode.
        ''' </remarks>
        ''' <returns>True if formulas and references are automatically updated during structural worksheet changes; otherwise false.</returns>
        Protected Friend MustOverride ReadOnly Property AutomaticallyUpdatesFormulasAndReferencesForStructuralChanges As Boolean

        ''' <summary>
        ''' Validates the requested formula and reference behavior for an operation that supports only the engine default.
        ''' </summary>
        ''' <param name="updateFormulasAndReferences">Requested behavior for automatic formula/reference updates.</param>
        ''' <exception cref="NotSupportedException">The engine cannot provide the requested formula/reference update behavior.</exception>
        Protected Sub ValidateFormulaReferenceUpdateRequest(updateFormulasAndReferences As Boolean)
            If updateFormulasAndReferences <> Me.AutomaticallyUpdatesFormulasAndReferencesForStructuralChanges Then
                Throw New NotSupportedException(Me.EngineName & " doesn't support structural worksheet changes with updateFormulasAndReferences = " & updateFormulasAndReferences.ToString)
            End If
        End Sub

        ''' <summary>
        ''' Converts legacy constructor arguments to load options before engine validation is applied.
        ''' </summary>
        ''' <param name="autoCalculationOnLoad">Whether formulas shall be calculated when loading the workbook.</param>
        ''' <param name="calculationModuleDisabled">Whether the engine calculation module shall be disabled.</param>
        ''' <param name="readOnly">Whether the workbook shall be opened read-only.</param>
        ''' <param name="passwordForOpening">Password used for opening the workbook.</param>
        ''' <returns>Load options representing the legacy constructor arguments.</returns>
        Protected Shared Function ConvertToUnvalidatedOptions(autoCalculationOnLoad As Boolean, calculationModuleDisabled As Boolean, [readOnly] As Boolean, passwordForOpening As String) As ExcelDataOperationsOptions
            Return New ExcelDataOperationsOptions(If([readOnly], ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite),
                                                  passwordForOpening,
                                                  Not autoCalculationOnLoad,
                                                  calculationModuleDisabled,
                                                  calculationModuleDisabled)

        End Function

        ''' <summary>
        ''' Creates or opens a workbook.
        ''' </summary>
        ''' <param name="file">Workbook file.</param>
        ''' <param name="mode">Mode used to open the workbook.</param>
        ''' <param name="autoCalculationOnLoad">Whether formulas are recalculated when the workbook is loaded.</param>
        ''' <param name="calculationModuleDisabled">Whether the calculation engine is disabled.</param>
        ''' <param name="readOnly">Whether the workbook is opened read-only.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Protected Sub New(file As String, mode As OpenMode, autoCalculationOnLoad As Boolean, calculationModuleDisabled As Boolean, [readOnly] As Boolean, passwordForOpening As String)
            Me.New(ConvertToUnvalidatedOptions(autoCalculationOnLoad, calculationModuleDisabled, [readOnly], passwordForOpening))
            If autoCalculationOnLoad AndAlso calculationModuleDisabled Then Throw New ArgumentException("Calculation engine is disabled, but AutoCalculation requested", NameOf(autoCalculationOnLoad))
            Me.AutoCalculationOnLoad = autoCalculationOnLoad
            Me.CalculationModuleDisabled = calculationModuleDisabled
            Me.ReadOnly = [readOnly]
            Select Case mode
                Case OpenMode.OpenExistingFile
                    Me.PasswordForOpening = passwordForOpening
                    Me.LoadAndInitializeWorkbookFile(file, Me.LoadOptions)
                Case OpenMode.CreateFile
                    Me.CreateAndInitializeWorkbookFile(file, Me.LoadOptions)
                    Me.ReadOnly = [readOnly] OrElse (file = Nothing)
                    Me.PasswordForOpening = passwordForOpening
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(mode))
            End Select
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="autoCalculationOnLoad">Whether formulas are recalculated when the workbook is loaded.</param>
        ''' <param name="calculationModuleDisabled">Whether the calculation engine is disabled.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Protected Sub New(data As Byte(), autoCalculationOnLoad As Boolean, calculationModuleDisabled As Boolean, passwordForOpening As String)
            Me.New(ConvertToUnvalidatedOptions(autoCalculationOnLoad, calculationModuleDisabled, True, passwordForOpening))
            If autoCalculationOnLoad AndAlso calculationModuleDisabled Then Throw New ArgumentException("Calculation engine is disabled, but AutoCalculation requested", NameOf(autoCalculationOnLoad))
            Me.AutoCalculationOnLoad = autoCalculationOnLoad
            Me.CalculationModuleDisabled = calculationModuleDisabled
            Me.ReadOnly = True
            'OpenMode.OpenExistingFile
            Me.PasswordForOpening = passwordForOpening
            Me.LoadAndInitializeWorkbookFile(data, Me.LoadOptions)
        End Sub

        ''' <summary>
        ''' Opens a workbook.
        ''' </summary>
        ''' <param name="data">Workbook data.</param>
        ''' <param name="autoCalculationOnLoad">Whether formulas are recalculated when the workbook is loaded.</param>
        ''' <param name="calculationModuleDisabled">Whether the calculation engine is disabled.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Protected Sub New(data As System.IO.Stream, autoCalculationOnLoad As Boolean, calculationModuleDisabled As Boolean, passwordForOpening As String)
            Me.New(ConvertToUnvalidatedOptions(autoCalculationOnLoad, calculationModuleDisabled, True, passwordForOpening))
            If autoCalculationOnLoad AndAlso calculationModuleDisabled Then Throw New ArgumentException("Calculation engine is disabled, but AutoCalculation requested", NameOf(autoCalculationOnLoad))
            Me.AutoCalculationOnLoad = autoCalculationOnLoad
            Me.CalculationModuleDisabled = calculationModuleDisabled
            Me.ReadOnly = True
            'OpenMode.OpenExistingFile
            Me.PasswordForOpening = passwordForOpening
            Me.LoadAndInitializeWorkbookFile(data, Me.LoadOptions)
        End Sub

        ''' <summary>
        ''' Creates a new instance for accessing Excel workbooks (still requires creating or loading of a workbook).
        ''' </summary>
        ''' <param name="autoCalculationOnLoad">Automatically do a full recalculation after workbook has been loaded</param>
        ''' <param name="calculationModuleDisabled">Disables the Excel calculation engine</param>
        ''' <param name="readOnly">Whether the workbook is opened read-only.</param>
        ''' <param name="passwordForOpening">Password required to open the workbook, or <see langword="Nothing"/> when no password is required.</param>
        <Obsolete("Use overloaded method with ExcelDataOperationsOptions", False)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Protected Sub New(autoCalculationOnLoad As Boolean, calculationModuleDisabled As Boolean, [readOnly] As Boolean, passwordForOpening As String)
            Me.New(ConvertToUnvalidatedOptions(autoCalculationOnLoad, calculationModuleDisabled, [readOnly], passwordForOpening))
            If autoCalculationOnLoad AndAlso calculationModuleDisabled Then Throw New ArgumentException("Calculation engine is disabled, but AutoCalculation requested", NameOf(autoCalculationOnLoad))
            Me.AutoCalculationOnLoad = autoCalculationOnLoad
            Me.CalculationModuleDisabled = calculationModuleDisabled
            Me.ReadOnly = [readOnly]
            Me.PasswordForOpening = passwordForOpening
        End Sub

        ''' <summary>
        ''' Reload a file from disk.
        ''' </summary>
        ''' <remarks>If workbook is still opened, workbook state like selected sheet can be restored from memory, otherwise state will be restored as saved in file</remarks>
        Public Sub ReloadFromFile()
            ReloadFromFileCore()
        End Sub

        ''' <summary>
        ''' Gets or sets the password for opening an Excel file.
        ''' </summary>
        ''' <returns>The password required to open the workbook, or <see langword="Nothing"/> when no password is configured.</returns>
        Public Property PasswordForOpening As String
            Get
                Using LockWorkbookOperation()
                    Return Me.LoadOptions.PasswordForOpening
                End Using
            End Get
            Set(value As String)
                Using LockWorkbookOperation()
                    Me.LoadOptions.PasswordForOpening = value
                End Using
            End Set
        End Property

        ''' <summary>
        ''' Gets or sets whether write protection for this file prevents Save but still allows SaveAs.
        ''' </summary>
        ''' <returns><see langword="True"/> if the workbook is read-only; otherwise, <see langword="False"/>.</returns>
        Public Property [ReadOnly] As Boolean
            Get
                Using LockWorkbookOperation()
                    Return Me.LoadOptions.FileWriteProtection = ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly
                End Using
            End Get
            Set(value As Boolean)
                Using LockWorkbookOperation()
                    Me.LoadOptions.FileWriteProtection = If(value, ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
                End Using
            End Set
        End Property

        ''' <summary>
        ''' The calculation module of involved Excel engine might be disabled due to insufficiency/incompleteness of 3rd party Excel (calculation) engines (except for single cell calculations).
        ''' </summary>
        ''' <returns><see langword="True"/> if the calculation engine is disabled; otherwise, <see langword="False"/>.</returns>
        Public Property CalculationModuleDisabled As Boolean
            Get
                Using LockWorkbookOperation()
                    Return Me.LoadOptions.DisableCalculationEngine.Value
                End Using
            End Get
            Set(value As Boolean)
                Using LockWorkbookOperation()
                    Me.LoadOptions.DisableCalculationEngine = value
                End Using
            End Set
        End Property

        ''' <summary>
        ''' If enabled, the calculation engine will do a full recalculation after loading a workbook.
        ''' </summary>
        ''' <returns><see langword="True"/> if the workbook is recalculated after loading; otherwise, <see langword="False"/>.</returns>
        Public Property AutoCalculationOnLoad As Boolean
            Get
                Using LockWorkbookOperation()
                    Return Not Me.LoadOptions.DisableInitialCalculation.Value
                End Using
            End Get
            Set(value As Boolean)
                Using LockWorkbookOperation()
                    Me.LoadOptions.DisableInitialCalculation = Not value
                End Using
            End Set
        End Property

        ''' <summary>
        ''' If enabled (default), the workbook setting will be reset to enabled AutoCalculation feature in all saved workbooks (but stays at its value in-memory).
        ''' If disabled, the workbook setting for AutoCalculation will be saved as it is.
        ''' </summary>
        ''' <returns><see langword="True"/> if saved workbooks are reset to automatic calculation; otherwise, <see langword="False"/>.</returns>
        ''' <remarks>Please note: this property is an engine property and defaults to True</remarks>
        Public Property AutoCalculationResetToEnabledForAllSavedWorkbooks As Boolean
            Get
                Using LockWorkbookOperation()
                    Return _autoCalculationResetToEnabledForAllSavedWorkbooks
                End Using
            End Get
            Set(value As Boolean)
                Using LockWorkbookOperation()
                    _autoCalculationResetToEnabledForAllSavedWorkbooks = value
                End Using
            End Set
        End Property

        Private _autoCalculationResetToEnabledForAllSavedWorkbooks As Boolean = True

        ''' <summary>
        ''' If enabled, the calculation engine will do a full recalculation after every modification.
        ''' If disabled, the calculation engine is not allowed to automatically/continuously calculate on every change and the user has to manually force a recalculation (typically by pressing F9 key in MS Excel).
        ''' </summary>
        ''' <returns><see langword="True"/> if automatic workbook calculation is enabled; otherwise, <see langword="False"/>.</returns>
        ''' <remarks>Please note: this property is a workbook property (not an engine property!)</remarks>
        <Obsolete("Use AutoCalculationEnabledWorkbookSetting instead", True)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Property AutoCalculationEnabled As Boolean
            Get
                Return AutoCalculationEnabledWorkbookSetting
            End Get
            Set(value As Boolean)
                AutoCalculationEnabledWorkbookSetting = value
            End Set
        End Property

        ''' <summary>
        ''' If enabled, the calculation engine will do a full recalculation after every modification.
        ''' If disabled, the calculation engine is not allowed to automatically/continuously calculate on every change and the user has to manually force a recalculation (typically by pressing F9 key in MS Excel).
        ''' </summary>
        ''' <returns><see langword="True"/> if automatic workbook calculation is enabled; otherwise, <see langword="False"/>.</returns>
        ''' <remarks>Please note: this property is a workbook property (not an engine property!)</remarks>
        Public Overridable Property AutoCalculationEnabledWorkbookSetting As Boolean
            Get
                Return Not Me.LoadOptions.DisableAutoCalculationInWorkbook.GetValueOrDefault
            End Get
            Set(value As Boolean)
                Me.LoadOptions.DisableAutoCalculationInWorkbook = Not value
            End Set
        End Property

        '''' <summary>
        '''' If calculation module is enabled and also AutoCalculationEnabled is enabled, then AutoCalculationEnabled is enabled effectively
        '''' </summary>
        '''' <returns></returns>
        'Protected Friend ReadOnly Property AutoCalculationEnabledEffectively As Boolean
        '    Get
        '        Return Me.CalculationModuleDisabled AndAlso Me.AutoCalculationEnabledWorkbookSetting
        '    End Get
        'End Property

        ''' <summary>
        ''' If calculation module is enabled and also AutoCalculationOnLoad is enabled, then AutoCalculationOnLoad is enabled effectively (regardless of AutoCalculationEnabled setting).
        ''' </summary>
        ''' <returns><see langword="True"/> if recalculation after loading is effective; otherwise, <see langword="False"/>.</returns>
        Protected Friend ReadOnly Property AutoCalculationOnLoadEffectively As Boolean
            Get
                Return Not Me.CalculationModuleDisabled AndAlso Me.AutoCalculationOnLoad
            End Get
        End Property

        ''' <summary>
        ''' Stores the workbook file path supplied during initialization or intended for the first save.
        ''' </summary>
        <CodeAnalysis.SuppressMessage("Design", "CA1051:Sichtbare Instanzfelder nicht deklarieren")>
        Protected _FilePath As String
        ''' <summary>
        ''' The file path as initialized in constructor (applies for saved files as well as for created, not-saved files with their intended file location on 1st save).
        ''' </summary>
        ''' <returns>The workbook file path.</returns>
        Public ReadOnly Property FilePath As String
            Get
                Using LockWorkbookOperation()
                    Return _FilePath
                End Using
            End Get
        End Property

        ''' <summary>
        ''' Closes the current workbook without saving.
        ''' </summary>
        Public MustOverride Sub Close()

        ''' <summary>
        ''' Gets whether the workbook has already been closed.
        ''' </summary>
        ''' <returns><see langword="True"/> if the workbook is closed; otherwise, <see langword="False"/>.</returns>
        Public MustOverride ReadOnly Property IsClosed As Boolean

        ''' <summary>Gets whether the open workbook has changes that have not been saved.</summary>
        ''' <returns><see langword="True"/> for unsaved changes, <see langword="False"/> for a clean workbook,
        ''' or <see langword="Nothing"/> if the engine cannot determine the state or no workbook is open.</returns>
        ''' <remarks>Saving a copy does not save the current workbook. Edits still pending in a caller's user interface are outside this property.</remarks>
        Public Overridable ReadOnly Property HasUnsavedChanges As Boolean?
            Get
                Return Nothing
            End Get
        End Property

        ''' <summary>
        ''' Closes the external Excel engine application (if applicable).
        ''' </summary>
        Public MustOverride Sub CloseExcelAppInstance()

        ''' <summary>
        ''' The current workbook file name (as it is known by the Excel engine).
        ''' </summary>
        ''' <returns>Null/Nothing if the file has been created in memory, but hasn't been saved OR the file name from last open/save action</returns>
        Protected Friend MustOverride ReadOnly Property WorkbookFilePath As String

        ''' <summary>
        ''' Saves modifications made to the workbook.
        ''' </summary>
        ''' <remarks>Depending on <see cref="AutoCalculationResetToEnabledForAllSavedWorkbooks"/>, <see cref="AutoCalculationEnabledWorkbookSetting"/> will be reset to <see langword="True"/> in the saved workbook.</remarks>
        Public Sub Save()
            Me.Save(SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
        End Sub

        ''' <summary>
        ''' Saves modifications made to the workbook.
        ''' </summary>
        ''' <param name="cachedCalculationsOption">Controls how cached formula results are handled when saving.</param>
        ''' <remarks>Depending on <see cref="AutoCalculationResetToEnabledForAllSavedWorkbooks"/>, <see cref="AutoCalculationEnabledWorkbookSetting"/> will be reset to <see langword="True"/> in the saved workbook.</remarks>
        Public Sub Save(cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            Me.Save(New Boolean?, cachedCalculationsOption)
        End Sub

        ''' <summary>
        ''' Saves modifications made to the workbook.
        ''' </summary>
        ''' <param name="recalculateWorkbook">True to force recalculation, False to forbid recalculation, null to use default rule</param>
        ''' <param name="cachedCalculationsOption">Controls how cached formula results are handled when saving.</param>
        ''' <remarks>Depending on <see cref="AutoCalculationResetToEnabledForAllSavedWorkbooks"/>, <see cref="AutoCalculationEnabledWorkbookSetting"/> will be reset to <see langword="True"/> in the saved workbook.</remarks>
        Public Sub Save(recalculateWorkbook As Boolean?, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            If SerializeWorkbookOperations Then WorkbookApplicationCallback.ThrowIfActive()
            SyncLock WorkbookSaveLock
                SaveCurrentFile(recalculateWorkbook, cachedCalculationsOption)
                OnSaved()
            End SyncLock
        End Sub

        Private Sub SaveCurrentFile(recalculateWorkbook As Boolean?, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            If Me.ReadOnly = True Then
                Throw New FileReadOnlyException("File is read-only and can't be saved at same location")
            End If
            PrepareVbaForSave(FilePath)

            If Me.FilePath <> Nothing AndAlso Me.WorkbookFilePath = Nothing Then
                'Created workbook, initial save must provide a file path, so use SaveAs method instead
                Me.SaveAs(Me.FilePath, recalculateWorkbook, cachedCalculationsOption)
            Else
                Dim DoRecalculateWorkbook As Boolean = Me.RecalculationRequired AndAlso Me.CalculationModuleDisabled = False
                If recalculateWorkbook.HasValue Then DoRecalculateWorkbook = recalculateWorkbook.Value
                If DoRecalculateWorkbook Then Me.RecalculateAll()

                Me.SaveInternal_ApplyCachedCalculationOption(cachedCalculationsOption)
                If Me.AutoCalculationResetToEnabledForAllSavedWorkbooks Then
                    Dim AutoCalcBuffer As Boolean = Me.AutoCalculationEnabledWorkbookSetting
                    Try
                        Me.AutoCalculationEnabledWorkbookSetting = True
                        Me.SaveInternal(cachedCalculationsOption)
                    Finally
                        Me.AutoCalculationEnabledWorkbookSetting = AutoCalcBuffer
                    End Try
                Else
                    Me.SaveInternal(cachedCalculationsOption)
                End If
            End If
        End Sub

        ''' <summary>
        ''' Applies CachedCalculation setting.
        ''' </summary>
        ''' <param name="cachedCalculationsOption">Controls how cached formula results are handled when saving.</param>
        <CodeAnalysis.SuppressMessage("Naming", "CA1707:Bezeichner dürfen keine Unterstriche enthalten")>
        Protected Overridable Sub SaveInternal_ApplyCachedCalculationOption(cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            If cachedCalculationsOption = SaveOptionsForDisabledCalculationEngines.DefaultBehaviour Then
                cachedCalculationsOption = SaveOptionsForDisabledCalculationEngines.NoReset
            End If
            Select Case cachedCalculationsOption
                Case SaveOptionsForDisabledCalculationEngines.AlwaysResetCalculatedValuesForForcedCellRecalculation
                    'do nothing
                Case SaveOptionsForDisabledCalculationEngines.ResetCalculatedValuesForForcedCellRecalculationIfRecalculationRequired
                   'do nothing
                Case SaveOptionsForDisabledCalculationEngines.NoReset
                    'do nothing
                Case Else
                    Throw New NotImplementedException("Invalid option: " & cachedCalculationsOption)
            End Select
        End Sub

        ''' <summary>
        ''' Saves modifications made to the workbook.
        ''' </summary>
        ''' <param name="cachedCalculationsOption">Controls how cached formula results are handled when saving.</param>
        Protected MustOverride Sub SaveInternal(cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)

        ''' <summary>
        ''' Saves workbook as another file.
        ''' </summary>
        ''' <param name="filePath">Path of the workbook file.</param>
        ''' <remarks>Depending on <see cref="AutoCalculationResetToEnabledForAllSavedWorkbooks"/>, <see cref="AutoCalculationEnabledWorkbookSetting"/> will be reset to <see langword="True"/> in the saved workbook.</remarks>
        <Obsolete("Use overloaded method", True)>
        <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)>
        Public Sub SaveAs(filePath As String)
            Me.SaveAs(filePath, SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
        End Sub

        ''' <summary>
        ''' Saves workbook as another file.
        ''' </summary>
        ''' <param name="filePath">Path of the workbook file.</param>
        ''' <param name="cachedCalculationsOption">Controls how cached formula results are handled when saving.</param>
        ''' <remarks>Depending on <see cref="AutoCalculationResetToEnabledForAllSavedWorkbooks"/>, <see cref="AutoCalculationEnabledWorkbookSetting"/> will be reset to <see langword="True"/> in the saved workbook.</remarks>
        Public Sub SaveAs(filePath As String, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            Me.SaveAs(filePath, New Boolean?, cachedCalculationsOption)
        End Sub

        ''' <summary>
        ''' Saves workbook as another file.
        ''' </summary>
        ''' <param name="filePath">Path of the workbook file.</param>
        ''' <param name="recalculateWorkbook">True to force recalculation, False to forbid recalculation, null to use default rule</param>
        ''' <param name="cachedCalculationsOption">Controls how cached formula results are handled when saving.</param>
        ''' <remarks>Depending on <see cref="AutoCalculationResetToEnabledForAllSavedWorkbooks"/>, <see cref="AutoCalculationEnabledWorkbookSetting"/> will be reset to <see langword="True"/> in the saved workbook.</remarks>
        Public Sub SaveAs(filePath As String, recalculateWorkbook As Boolean?, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            If SerializeWorkbookOperations Then WorkbookApplicationCallback.ThrowIfActive()
            SyncLock WorkbookSaveLock
                Me.SaveAs_Internal(filePath, recalculateWorkbook, cachedCalculationsOption, SaveMethodMode.SaveAs)
                OnSavedAs(Me.FilePath)
                OnSaved()
            End SyncLock
        End Sub

        ''' <summary>
        ''' Saves workbook as another file, but keep current file path and read-only status.
        ''' </summary>
        ''' <param name="filePath">Path of the workbook file.</param>
        ''' <param name="cachedCalculationsOption">Controls how cached formula results are handled when saving.</param>
        ''' <remarks>Depending on <see cref="AutoCalculationResetToEnabledForAllSavedWorkbooks"/>, <see cref="AutoCalculationEnabledWorkbookSetting"/> will be reset to <see langword="True"/> in the saved workbook.</remarks>
        Public Sub SaveCopyAs(filePath As String, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            Me.SaveCopyAs(filePath, New Boolean?, cachedCalculationsOption)
        End Sub

        ''' <summary>
        ''' Saves workbook as another file, but keep current file path and read-only status.
        ''' </summary>
        ''' <param name="filePath">Path of the workbook file.</param>
        ''' <param name="recalculateWorkbook">True to force recalculation, False to forbid recalculation, null to use default rule</param>
        ''' <param name="cachedCalculationsOption">Controls how cached formula results are handled when saving.</param>
        ''' <remarks>Depending on <see cref="AutoCalculationResetToEnabledForAllSavedWorkbooks"/>, <see cref="AutoCalculationEnabledWorkbookSetting"/> will be reset to <see langword="True"/> in the saved workbook.</remarks>
        Public Sub SaveCopyAs(filePath As String, recalculateWorkbook As Boolean?, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            If SerializeWorkbookOperations Then WorkbookApplicationCallback.ThrowIfActive()
            SyncLock WorkbookSaveLock
                SaveCopyAsCore(filePath, recalculateWorkbook, cachedCalculationsOption)
            End SyncLock
        End Sub

        ''' <summary>Serializes saves and engine operations that share workbook state.</summary>
        Protected ReadOnly Property WorkbookSaveLock As Object = New Object()

        ''' <summary>Writes a copy of the workbook to a separate file.</summary>
        ''' <param name="filePath">Destination path.</param>
        ''' <param name="recalculateWorkbook">Whether to recalculate, or use the default when omitted.</param>
        ''' <param name="cachedCalculationsOption">Controls whether to clear cached formula results.</param>
        Protected Overridable Sub SaveCopyAsCore(filePath As String, recalculateWorkbook As Boolean?, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)
            Me.SaveAs_Internal(filePath, recalculateWorkbook, cachedCalculationsOption, SaveMethodMode.SaveCopyAs)
        End Sub

        ''' <summary>Applies the engine's VBA policy before saving.</summary>
        ''' <param name="destination">Destination path.</param>
        Protected Overridable Sub PrepareVbaForSave(destination As String)
            Select Case IO.Path.GetExtension(destination)?.ToLowerInvariant()
                Case ".xlsx", ".xltx"
                    If Me.HasVbaProject Then
                        Throw New NotSupportedException("Remove the VBA project using RemoveVbaProject() before saving as a macro-free workbook or template.")
                    End If
                    Me.RemoveVbaProject()
            End Select
        End Sub

        ''' <summary>Updates engine state after the workbook has been saved to a new path.</summary>
        ''' <param name="destination">The new workbook path.</param>
        Protected Overridable Sub OnSavedAs(destination As String)
        End Sub

        ''' <summary>Updates engine state after successfully saving the current workbook.</summary>
        ''' <remarks>Called after save-specific settings have been restored and the destination has been accepted.</remarks>
        Protected Overridable Sub OnSaved()
        End Sub

        Private Enum SaveMethodMode As Byte
            Save = 0
            SaveAs = 1
            SaveCopyAs = 2
        End Enum

        ''' <summary>
        ''' Saves workbook as another file.
        ''' </summary>
        ''' <param name="filePath"></param>
        ''' <param name="recalculateWorkbook">True to force recalculation, False to forbid recalculation, null to use default rule</param>
        ''' <param name="cachedCalculationsOption"></param>
        ''' <remarks>Depending on <see cref="AutoCalculationResetToEnabledForAllSavedWorkbooks"/>, <see cref="AutoCalculationEnabledWorkbookSetting"/> will be reset to <see langword="True"/> in the saved workbook.</remarks>
        Private Sub SaveAs_Internal(filePath As String, recalculateWorkbook As Boolean?, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines, saveMode As SaveMethodMode)
            If saveMode = SaveMethodMode.Save Then Throw New NotImplementedException("SaveMethodMode.Save not fully implemented / Save method still calls Save_Internal instead of SaveAs_Internal")
            If Me.ReadOnly = True AndAlso Me._FilePath = filePath AndAlso Me.WorkbookFilePath <> Nothing Then
                Throw New FileReadOnlyException("File """ & filePath & """ is read-only and can't be saved at same location")
            End If
            Dim OriginalFilePath As String = Me._FilePath
            Dim OriginalReadOnlyStatus As Boolean = Me.ReadOnly
            Dim SaveFilePath As New System.IO.FileInfo(filePath)

            PrepareVbaForSave(filePath)

            Dim DoRecalculateWorkbook As Boolean = Me.RecalculationRequired AndAlso Me.CalculationModuleDisabled = False
            If recalculateWorkbook.HasValue Then DoRecalculateWorkbook = recalculateWorkbook.Value
            If DoRecalculateWorkbook Then Me.RecalculateAll()

            Me.SaveInternal_ApplyCachedCalculationOption(cachedCalculationsOption)
            If Me.AutoCalculationResetToEnabledForAllSavedWorkbooks Then
                Dim AutoCalcBuffer As Boolean = Me.AutoCalculationEnabledWorkbookSetting
                Try
                    Me.AutoCalculationEnabledWorkbookSetting = True
                    Me.SaveAsInternal(SaveFilePath.FullName, cachedCalculationsOption)
                Finally
                    Me.AutoCalculationEnabledWorkbookSetting = AutoCalcBuffer
                End Try
            Else
                Me.SaveAsInternal(SaveFilePath.FullName, cachedCalculationsOption)
            End If
            Select Case saveMode
                Case SaveMethodMode.Save
                    'Keep original file path and read-only status - or force both to original values in case of temporary change in SaveAsInternal (e.g. for workarounds with RemoveVbaProject)
                    Me._FilePath = OriginalFilePath
                    Me.ReadOnly = OriginalReadOnlyStatus
                Case SaveMethodMode.SaveAs
                    'Accept new file path and set read-only status to false
                    Me._FilePath = SaveFilePath.FullName
                    Me.ReadOnly = False
                Case SaveMethodMode.SaveCopyAs
                    'Update file path and read-only status only if not in SaveAsCopy mode, otherwise keep original file path and read-only status (as in SaveAsCopy mode, the file is just saved to another location, but the current file path and read-only status of the engine instance should not be changed)
                    Me._FilePath = OriginalFilePath
                    Me.ReadOnly = OriginalReadOnlyStatus
                Case Else
                    Throw New NotImplementedException("Invalid save mode: " & saveMode.ToString)
            End Select
        End Sub

        ''' <summary>
        ''' Defines how cached formula results are handled when saving with disabled calculation engines.
        ''' </summary>
        Public Enum SaveOptionsForDisabledCalculationEngines As Byte
            ''' <summary>
            ''' Uses the engine's default handling for cached formula results.
            ''' </summary>
            <System.ComponentModel.EditorBrowsable(ComponentModel.EditorBrowsableState.Never)> DefaultBehaviour = 0
            ''' <summary>
            ''' No reset of cached calculation values of formula cells.
            ''' </summary>
            NoReset = 1
            ''' <summary>
            ''' Resets cached calculation values of formula cells.
            ''' </summary>
            AlwaysResetCalculatedValuesForForcedCellRecalculation = 2
            ''' <summary>
            ''' Resets cached calculation values of formula cells if a recalculation is requested.
            ''' </summary>
            ResetCalculatedValuesForForcedCellRecalculationIfRecalculationRequired = 3
        End Enum

        ''' <summary>
        ''' Performs the engine-specific save operation to the specified file path.
        ''' </summary>
        ''' <param name="fileName">Target workbook file path.</param>
        ''' <param name="cachedCalculationsOption">Option for handling cached formula results while saving.</param>
        Protected MustOverride Sub SaveAsInternal(fileName As String, cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines)

        ''' <summary>Ensures that a workbook being saved contains a visible worksheet or chart sheet.</summary>
        ''' <remarks>Call this from the save implementation of an engine that supports editing without visible sheets.</remarks>
        ''' <param name="requireWorksheet">Requires a visible worksheet even if there is already a visible chart sheet.</param>
        Protected Sub EnsureVisibleSheetForSave(Optional requireWorksheet As Boolean = False)
            Dim names = SheetNames()
            Dim eligibleNames = If(requireWorksheet, WorkSheetNames(), names)
            If eligibleNames.Any(Function(sheetName) Not IsHiddenSheet(sheetName)) Then Return
            Dim existing As New HashSet(Of String)(names, StringComparer.OrdinalIgnoreCase)
            Dim index = 1
            Dim name As String
            Do
                name = "Sheet" & index.ToString(System.Globalization.CultureInfo.InvariantCulture)
                index += 1
            Loop While existing.Contains(name)
            AddSheet(name)
            SelectSheet(name)
        End Sub

        ''' <summary>Lists worksheet and chart sheet names together in workbook tab order.</summary>
        ''' <returns>The combined list of tab names. Use the list's Count property for the total.</returns>
        Public MustOverride Function SheetNames() As List(Of String)

        ''' <summary>Finds the zero-based index in the combined worksheet and chart sheet tab order.</summary>
        ''' <param name="sheetName">The worksheet or chart sheet name.</param>
        ''' <returns>The index in <see cref="SheetNames"/>, or -1 if the name is absent.</returns>
        Public Overridable Function SheetIndex(ByVal sheetName As String) As Integer
            Return Me.SheetNames.IndexOf(sheetName)
        End Function

        ''' <summary>Lists the worksheet names in workbook order.</summary>
        ''' <returns>The worksheet names. Use the list's Count property for the number of worksheets.</returns>
        Public MustOverride Function WorkSheetNames() As List(Of String)

        ''' <summary>Finds the zero-based index among worksheets.</summary>
        ''' <param name="workSheetName">The worksheet name.</param>
        ''' <returns>The index in <see cref="WorkSheetNames"/>, or -1 if the name is absent.</returns>
        Public Function WorkSheetIndex(ByVal workSheetName As String) As Integer
            Return Me.WorkSheetNames.IndexOf(workSheetName)
        End Function

        ''' <summary>Lists the chart sheet names in workbook order.</summary>
        ''' <returns>The chart sheet names. Use the list's Count property for the number of chart sheets.</returns>
        Public MustOverride Function ChartSheetNames() As List(Of String)

        ''' <summary>Finds the zero-based index among chart sheets.</summary>
        ''' <param name="chartName">The chart sheet name.</param>
        ''' <returns>The index in <see cref="ChartSheetNames"/>, or -1 if the name is absent.</returns>
        Public Function ChartSheetIndex(ByVal chartName As String) As Integer
            Return Me.ChartSheetNames.IndexOf(chartName)
        End Function

        ''' <summary>
        ''' Reads a cell value.
        ''' </summary>
        ''' <typeparam name="T">Type of the requested cell value.</typeparam>
        ''' <param name="cell">Target cell.</param>
        ''' <returns>The cell values in the range.</returns>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public MustOverride Function LookupCellValue(Of T)(cell As ExcelCell) As T Implements ILegacyCellValueReader.ReadCellValue

        ''' <summary>
        ''' Reads several cell values.
        ''' </summary>
        ''' <typeparam name="T">Type of the requested cell value.</typeparam>
        ''' <param name="range">Target cell range.</param>
        ''' <returns>The cell value.</returns>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Function LookupCellValue(Of T)(range As ExcelRange) As List(Of T)
            Using LockWorkbookOperation()
                Dim Result As New List(Of T)
                For Each Cell As ExcelCell In range
                    Result.Add(ReadLegacyCellValue(Of T)(Cell))
                Next
                Return Result
            End Using
        End Function

        ''' <summary>
        ''' Reads a cell value.
        ''' </summary>
        ''' <typeparam name="T">Type of the requested cell value.</typeparam>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">zero-based row number</param>
        ''' <param name="columnIndex">zero-based column number</param>
        ''' <returns>The cell value.</returns>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public MustOverride Function LookupCellValue(Of T)(sheetName As String, rowIndex As Integer, columnIndex As Integer) As T Implements ILegacyCellValueReader.ReadCellValue

        ''' <summary>
        ''' Reads a cell value.
        ''' </summary>
        ''' <typeparam name="T">Type of the requested cell value.</typeparam>
        ''' <param name="cell">Target cell.</param>
        ''' <returns>The converted cell value, or <see langword="Nothing"/> when the value cannot be converted.</returns>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        Public MustOverride Function TryLookupCellValue(Of T As Structure)(cell As ExcelCell) As T?

        ''' <summary>
        ''' Reads a cell value.
        ''' </summary>
        ''' <typeparam name="T">Type of the requested cell value.</typeparam>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">zero-based row number</param>
        ''' <param name="columnIndex">zero-based column number</param>
        ''' <returns>The converted cell value, or <see langword="Nothing"/> when the value cannot be converted.</returns>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        Public MustOverride Function TryLookupCellValue(Of T As Structure)(sheetName As String, rowIndex As Integer, columnIndex As Integer) As T?

        ''' <summary>
        ''' Reads a cell value.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">zero-based row number</param>
        ''' <param name="columnIndex">zero-based column number</param>
        ''' <returns>The cell value.</returns>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public MustOverride Function LookupCellValueAsObject(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Object Implements ILegacyCellValueReader.ReadCellValueAsObject

        ''' <summary>
        ''' Reads a cell value.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        ''' <returns>The cell value.</returns>
        ''' <remarks>Cell values with spaces will be converted to null values in case of method call with types bool, byte, int32, int64, double, decimal</remarks>
        <Obsolete("Use the overload with an explicit FormulaCalculationMode argument.", True)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Function LookupCellValueAsObject(cell As ExcelCell) As Object
            If cell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(cell)
            Return ReadLegacyCellValueAsObject(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <inheritdoc cref="LookupCellFormula(String, Integer, Integer)"/>
        ''' <param name="cell">The address of the target cell.</param>
        Public MustOverride Function LookupCellFormula(cell As ExcelCell) As String

        ''' <summary>
        ''' Reads a cell formula.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">zero-based row number</param>
        ''' <param name="columnIndex">zero-based column number</param>
        ''' <returns>The effective formula for the cell address, or <see langword="Nothing"/> when the cell has no formula.</returns>
        ''' <remarks>Use the cell-value lookup APIs to read the calculated result. In Open XML the worksheet function <c>FORMULATEXT</c> can produce localized formula text as its calculated result.</remarks>
        Public MustOverride Function LookupCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String

        ''' <summary>
        ''' Determines whether a cell is locked.
        ''' </summary>
        ''' <param name="cell">Cell address to inspect.</param>
        ''' <returns><see langword="True"/> when the cell is locked; otherwise <see langword="False"/>.</returns>
        Public MustOverride Function LookupCellIsLocked(cell As ExcelCell) As Boolean

        ''' <summary>
        ''' Determines whether a cell is locked.
        ''' </summary>
        ''' <param name="sheetName">Worksheet name.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        ''' <returns><see langword="True"/> when the cell is locked; otherwise <see langword="False"/>.</returns>
        Public MustOverride Function LookupCellIsLocked(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean

        ''' <summary>
        ''' Writes a cell value.
        ''' </summary>
        ''' <typeparam name="T">Type of the value to write.</typeparam>
        ''' <param name="cell">Target cell.</param>
        ''' <param name="value">Value to assign.</param>
        Public MustOverride Sub WriteCellValue(Of T)(cell As ExcelCell, value As T)

        ''' <summary>
        ''' Writes a cell value.
        ''' </summary>
        ''' <typeparam name="T">Type of the value to write.</typeparam>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">zero-based row number</param>
        ''' <param name="columnIndex">zero-based column number</param>
        ''' <param name="value">Value to assign.</param>
        Public MustOverride Sub WriteCellValue(Of T)(sheetName As String, rowIndex As Integer, columnIndex As Integer, value As T)

        ''' <summary>
        ''' Writes a cell formula.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">zero-based row number</param>
        ''' <param name="columnIndex">zero-based column number</param>
        ''' <param name="formula">The formula without a leading equals sign. For portable formulas, use English function names, a period as the decimal separator and a comma as the argument separator, for example <c>SUM(1.5,2)</c>.</param>
        ''' <param name="immediatelyCalculateCellValue">Whether the formula result is calculated immediately.</param>
        ''' <remarks>In Open XML, <see cref="ExcelDataOperationsOptions.FormulaEvaluationCulture"/> affects calculation, including the conversion of text inside a formula. The formula itself uses invariant syntax.</remarks>
        Public MustOverride Sub WriteCellFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer, formula As String, immediatelyCalculateCellValue As Boolean)

        Private _RecalculationRequired As Boolean?
        ''' <summary>
        ''' Modifications require a full recalculation.
        ''' </summary>
        ''' <returns><see langword="True"/> if recalculation is required; otherwise, <see langword="False"/>.</returns>
        Public Property RecalculationRequired As Boolean
            Get
                Using LockWorkbookOperation()
                    Return Me._RecalculationRequired.GetValueOrDefault(False)
                End Using
            End Get
            Set(value As Boolean)
                Using LockWorkbookOperation()
                    _RecalculationRequired = value
                End Using
            End Set
        End Property

        ''' <summary>
        ''' Loads a workbook from a file.
        ''' </summary>
        ''' <param name="file">Workbook file to load.</param>
        Protected MustOverride Sub LoadWorkbook(file As System.IO.FileInfo)

        ''' <summary>
        ''' Loads a workbook file and applies post-load initialization.
        ''' </summary>
        ''' <param name="inputPath">Workbook file path to load.</param>
        ''' <param name="options">Load options to apply after loading.</param>
        Protected Sub LoadAndInitializeWorkbookFile(inputPath As String, options As ExcelDataOperationsOptions)
            If inputPath = Nothing Then Throw New ArgumentNullException(NameOf(inputPath))
            '1st, close an exsting workbook instance, preserving most valuable states (e.g. selected sheet)
            If Me.IsClosed = False Then
                Me.Close()
            End If
            'Load the changed worksheet
            Me._FilePath = inputPath
            Dim file As New System.IO.FileInfo(inputPath)
            If file.Exists = False Then
                Throw New System.IO.FileNotFoundException("Missing file: " & file.ToString, file.ToString)
            End If
            Me.LoadWorkbook(file)
            Me.PostLoadOrCreateWorkbook(options)
        End Sub

        ''' <summary>
        ''' Loads a workbook from binary data.
        ''' </summary>
        ''' <param name="data">Workbook binary data.</param>
        Protected MustOverride Sub LoadWorkbook(data As Byte())

        ''' <summary>
        ''' Loads a workbook from binary data and applies post-load initialization.
        ''' </summary>
        ''' <param name="data">Workbook binary data.</param>
        ''' <param name="options">Load options to apply after loading.</param>
        Protected Sub LoadAndInitializeWorkbookFile(data As Byte(), options As ExcelDataOperationsOptions)
            '1st, close an exsting workbook instance
            If Me.IsClosed = False Then Me.Close()
            'Load the changed worksheet
            Me._FilePath = Nothing
            Me.LoadWorkbook(data)
            Me.PostLoadOrCreateWorkbook(options)
        End Sub

        ''' <summary>
        ''' Loads a workbook from a stream.
        ''' </summary>
        ''' <param name="data">Workbook data stream.</param>
        Protected MustOverride Sub LoadWorkbook(data As System.IO.Stream)

        ''' <summary>
        ''' Loads a workbook from a stream and applies post-load initialization.
        ''' </summary>
        ''' <param name="data">Workbook data stream.</param>
        ''' <param name="options">Load options to apply after loading.</param>
        Protected Sub LoadAndInitializeWorkbookFile(data As System.IO.Stream, options As ExcelDataOperationsOptions)
            '1st, close an exsting workbook instance
            If Me.IsClosed = False Then Me.Close()
            'Load the changed worksheet
            Me._FilePath = Nothing
            Me.LoadWorkbook(data)
            Me.PostLoadOrCreateWorkbook(options)
        End Sub

        ''' <summary>
        ''' Creates a new workbook in the current engine.
        ''' </summary>
        Protected MustOverride Sub CreateWorkbook()

        ''' <summary>
        ''' Creates a new workbook.
        ''' </summary>
        ''' <param name="intendedFilePath">If the file path is already known, the file will be checked to not exist already and the file path will be used for later saving</param>
        ''' <param name="options">Options controlling the operation.</param>
        Protected Sub CreateAndInitializeWorkbookFile(intendedFilePath As String, options As ExcelDataOperationsOptions)
            'Load the changed worksheet
            If intendedFilePath <> Nothing Then
                Me._FilePath = intendedFilePath
                Dim file As New System.IO.FileInfo(intendedFilePath)
                If file.Exists = True Then
                    Throw New FileAlreadyExistsException(Me.FilePath)
                End If
            Else
                Me._FilePath = Nothing
            End If
            Me.CreateWorkbook()
            Me.PostLoadOrCreateWorkbook(options)
        End Sub

        ''' <summary>
        ''' Assign default options, perform required calculations.
        ''' </summary>
        ''' <param name="options">Options controlling the operation.</param>
        Protected Sub PostLoadOrCreateWorkbook(options As ExcelDataOperationsOptions)
            If options.DisableAutoCalculationInWorkbook.HasValue Then
                Me.AutoCalculationEnabledWorkbookSetting = options.DisableAutoCalculationInWorkbook.Value 'Update local internal value of property to the workbook's setting
            End If
            If Me.AutoCalculationOnLoadEffectively Then
                Me.RecalculateAll()
            End If
        End Sub

        ''' <summary>
        ''' Removes invalid or obsolete workbook range names.
        ''' </summary>
        Public MustOverride Sub CleanupRangeNames()

        ''' <summary>
        ''' Looks up the last content column index (zero-based index) (the last content cell might differ from Excel's special cell xlLastCell).
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The zero-based column index.</returns>
        Public Function LookupLastContentColumnIndex(sheetName As String) As Integer
            Using LockWorkbookOperation()
                Return Me.LookupLastContentColumnIndex(sheetName, Me.FindLastMergedCellNonEmpty(sheetName))
            End Using
        End Function

        ''' <summary>
        ''' Looks up the last content column index (zero-based index) (the last content cell might differ from Excel's special cell xlLastCell).
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="lastMergedCellNotEmpty">Whether a merged range is considered non-empty when only its last cell contains a value.</param>
        ''' <returns>The zero-based column index.</returns>
        Protected Overridable Function LookupLastContentColumnIndex(sheetName As String, lastMergedCellNotEmpty As ExcelCell) As Integer
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim LastCell As ExcelCell = Me.LookupLastCell(sheetName)
            Dim autoSuggestionLastRowIndex As Integer = LastCell.RowIndex
            Dim autoSuggestedResult As Integer = LastCell.ColumnIndex
            Dim lastMergeCellRowIndex As Integer
            Dim lastMergeCellColumnIndex As Integer
            If lastMergedCellNotEmpty IsNot Nothing Then
                lastMergeCellRowIndex = lastMergedCellNotEmpty.RowIndex
                lastMergeCellColumnIndex = lastMergedCellNotEmpty.ColumnIndex
            Else
                lastMergeCellRowIndex = 0
                lastMergeCellColumnIndex = 0
            End If
            'Find last content cell
            For colCounter As Integer = autoSuggestedResult To lastMergeCellColumnIndex Step -1
                For rowCounter As Integer = 0 To autoSuggestionLastRowIndex
                    If IsEmptyCell(sheetName, rowCounter, colCounter) = False Then
                        Return System.Math.Max(lastMergeCellColumnIndex, colCounter)
                    End If
                Next
            Next
            Return System.Math.Max(lastMergeCellColumnIndex, 0)
        End Function

        ''' <summary>
        ''' Looks up the last content row index (zero-based index) (the last content cell might differ from Excel's special cell xlLastCell).
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The zero-based row index.</returns>
        Public Overridable Function LookupLastContentRowIndex(sheetName As String) As Integer
            Using LockWorkbookOperation()
                Return Me.LookupLastContentRowIndex(sheetName, Me.FindLastMergedCellNonEmpty(sheetName))
            End Using
        End Function

        ''' <summary>
        ''' Looks up the last content row index (zero-based index) (the last content cell might differ from Excel's special cell xlLastCell).
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="lastMergedCellNotEmpty">Whether a merged range is considered non-empty when only its last cell contains a value.</param>
        ''' <returns>The zero-based row index.</returns>
        Protected Overridable Function LookupLastContentRowIndex(sheetName As String, lastMergedCellNotEmpty As ExcelCell) As Integer
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Dim LastCell As ExcelCell = Me.LookupLastCell(sheetName)
            Dim autoSuggestionLastColumnIndex As Integer = LastCell.ColumnIndex
            Dim autoSuggestedResult As Integer = LastCell.RowIndex
            Dim lastMergeCellRowIndex As Integer
            Dim lastMergeCellColumnIndex As Integer
            If lastMergedCellNotEmpty IsNot Nothing Then
                lastMergeCellRowIndex = lastMergedCellNotEmpty.RowIndex
                lastMergeCellColumnIndex = lastMergedCellNotEmpty.ColumnIndex
            Else
                lastMergeCellRowIndex = 0
                lastMergeCellColumnIndex = 0
            End If
            'Find last content cell
            For rowCounter As Integer = autoSuggestedResult To lastMergeCellRowIndex Step -1
                For colCounter As Integer = 0 To autoSuggestionLastColumnIndex
                    If IsEmptyCell(sheetName, rowCounter, colCounter) = False Then
                        Return System.Math.Max(lastMergeCellRowIndex, rowCounter)
                    End If
                Next
            Next
            Return System.Math.Max(lastMergeCellRowIndex, 0)
        End Function

        ''' <summary>
        ''' Looks up the last content cell (the last content cell might differ from Excel's special cell xlLastCell).
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The located cell.</returns>
        ''' <remarks>Please note: there might be a performance impact (especially with MS Excel interop) in comparison to <see cref="LookupLastCell(String)"/> to check all relevant cells due to required COM overhead</remarks>
        Public Function LookupLastContentCell(sheetName As String) As ExcelCell
            Using LockWorkbookOperation()
                If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
                Dim LastMergedCellsNonEmpty As ExcelCell = Me.FindLastMergedCellNonEmpty(sheetName)
                Dim CellRowIndex As Integer = Me.LookupLastContentRowIndex(sheetName, LastMergedCellsNonEmpty)
                Dim CellColIndex As Integer = Me.LookupLastContentColumnIndex(sheetName, LastMergedCellsNonEmpty)
                Return New ExcelOps.ExcelCell(sheetName, CellRowIndex, CellColIndex, Nothing)
            End Using
        End Function

        ''' <summary>
        ''' Looks up the zero-based column index of the last used cell.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The zero-based column index.</returns>
        Public Function LookupLastColumnIndex(sheetName As String) As Integer
            Return Me.LookupLastCell(sheetName).ColumnIndex
        End Function

        ''' <summary>
        ''' Looks up the zero-based row index of the last used cell.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The zero-based row index.</returns>
        Public Function LookupLastRowIndex(sheetName As String) As Integer
            Return Me.LookupLastCell(sheetName).RowIndex
        End Function

        ''' <summary>
        ''' Looks up the bottom-right corner of the worksheet's used range.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The address at the greatest used row and column. The cell at that address can be empty.</returns>
        ''' <remarks>Corresponds to Excel's <c>xlCellTypeLastCell</c>. When the result changes after an edit depends on the engine.</remarks>
        Public MustOverride Function LookupLastCell(sheetName As String) As ExcelCell

        ''' <summary>
        ''' Looks up the first unlocked cell (search row by row, then column by column).
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The located cell.</returns>
        Public Function LookupFirstUnlockedCell(sheetName As String) As ExcelCell
            Using LockWorkbookOperation()
                Dim LastCell As ExcelCell = Me.LookupLastCell(sheetName)
                Dim FoundFirstUnlockedCell As ExcelCell = Nothing
                For MyRowCounterIndex As Integer = 0 To LastCell.RowIndex
                    For MyColCounterIndex As Integer = 0 To LastCell.ColumnIndex
                        If Me.LookupCellIsLocked(sheetName, MyRowCounterIndex, MyColCounterIndex) = False Then
                            FoundFirstUnlockedCell = New ExcelCell(sheetName, MyRowCounterIndex, MyColCounterIndex, ExcelCell.ValueTypes.All)
                        End If
                        If FoundFirstUnlockedCell IsNot Nothing Then
                            Exit For
                        End If
                    Next
                    If FoundFirstUnlockedCell IsNot Nothing Then
                        Exit For
                    End If
                Next
                Return FoundFirstUnlockedCell
            End Using
        End Function

        ''' <summary>
        ''' Looks up the first unlocked cell (search row by row, then column by column) or alternatively the first cell (A1).
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>The located cell.</returns>
        Public Function LookupFirstUnlockedCellOrFirstCell(sheetName As String) As ExcelCell
            Using LockWorkbookOperation()
                Dim FoundFirstUnlockedCell As ExcelCell = Me.LookupFirstUnlockedCell(sheetName)
                If FoundFirstUnlockedCell IsNot Nothing Then
                    Return FoundFirstUnlockedCell
                Else
                    Return New ExcelCell(sheetName, "A1", ExcelCell.ValueTypes.All)
                End If
            End Using
        End Function

        ''' <summary>
        ''' Looks up the row index (zero-based index).
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        ''' <returns>The zero-based row index.</returns>
        Public MustOverride Function LookupRowIndex(cell As ExcelOps.ExcelCell) As Integer

        ''' <summary>
        ''' Looks up the column index (zero-based index).
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        ''' <returns>The zero-based column index.</returns>
        Public MustOverride Function LookupColumnIndex(cell As ExcelOps.ExcelCell) As Integer

        ''' <summary>
        ''' Removes specified rows.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="startRowIndex">zero-based row number</param>
        ''' <param name="rows">Number of rows to remove</param>
        <Obsolete("Use overloaded methods", False)>
        Public Sub RemoveRows(sheetName As String, startRowIndex As Integer, rows As Integer)
            Me.RemoveRows(sheetName, startRowIndex, rows, Me.AutomaticallyUpdatesFormulasAndReferencesForStructuralChanges)
        End Sub

        ''' <summary>
        ''' Inserts one or more columns.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to change</param>
        ''' <param name="columnIndex">Zero-based index of the column to insert before</param>
        ''' <param name="columns">Number of columns to insert</param>
        ''' <param name="updateFormulasAndReferences">True to require automatic formula/reference updates; false to require formulas/references to remain unchanged. Engines must throw <see cref="NotSupportedException"/> when they cannot provide the requested behavior.</param>
        Public MustOverride Sub AddColumn(sheetName As String, columnIndex As Integer, columns As Integer, updateFormulasAndReferences As Boolean)

        ''' <summary>
        ''' Inserts one or more rows.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to change</param>
        ''' <param name="rowIndex">Zero-based index of the row to insert before</param>
        ''' <param name="rows">Number of rows to insert</param>
        ''' <param name="updateFormulasAndReferences">True to require automatic formula/reference updates; false to require formulas/references to remain unchanged. Engines must throw <see cref="NotSupportedException"/> when they cannot provide the requested behavior.</param>
        Public MustOverride Sub AddRow(sheetName As String, rowIndex As Integer, rows As Integer, updateFormulasAndReferences As Boolean)

        ''' <summary>
        ''' Inserts a rectangular cell range.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to change</param>
        ''' <param name="rowIndex">Zero-based row index of the upper-left cell of the insertion range</param>
        ''' <param name="columnIndex">Zero-based column index of the upper-left cell of the insertion range</param>
        ''' <param name="rows">Number of rows in the insertion range</param>
        ''' <param name="columns">Number of columns in the insertion range</param>
        ''' <param name="shiftDirection">Direction in which existing cells shall be shifted</param>
        ''' <param name="updateFormulasAndReferences">True to require automatic formula/reference updates; false to require formulas/references to remain unchanged. Engines must throw <see cref="NotSupportedException"/> when they cannot provide the requested behavior.</param>
        Public MustOverride Sub AddCells(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer, shiftDirection As CellInsertShiftDirection, updateFormulasAndReferences As Boolean)

        ''' <summary>
        ''' Removes one or more columns.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to change</param>
        ''' <param name="startColumnIndex">Zero-based column index of the first column to remove</param>
        ''' <param name="columns">Number of columns to remove</param>
        ''' <param name="updateFormulasAndReferences">True to require automatic formula/reference updates; false to require formulas/references to remain unchanged. Engines must throw <see cref="NotSupportedException"/> when they cannot provide the requested behavior.</param>
        Public MustOverride Sub RemoveColumns(sheetName As String, startColumnIndex As Integer, columns As Integer, updateFormulasAndReferences As Boolean)

        ''' <summary>
        ''' Removes one or more rows.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to change</param>
        ''' <param name="startRowIndex">Zero-based row index of the first row to remove</param>
        ''' <param name="rows">Number of rows to remove</param>
        ''' <param name="updateFormulasAndReferences">True to require automatic formula/reference updates; false to require formulas/references to remain unchanged. Engines must throw <see cref="NotSupportedException"/> when they cannot provide the requested behavior.</param>
        Public MustOverride Sub RemoveRows(sheetName As String, startRowIndex As Integer, rows As Integer, updateFormulasAndReferences As Boolean)

        ''' <summary>
        ''' Removes a rectangular cell range.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to change</param>
        ''' <param name="rowIndex">Zero-based row index of the upper-left cell of the removal range</param>
        ''' <param name="columnIndex">Zero-based column index of the upper-left cell of the removal range</param>
        ''' <param name="rows">Number of rows in the removal range</param>
        ''' <param name="columns">Number of columns in the removal range</param>
        ''' <param name="shiftDirection">Direction from which remaining cells shall be shifted into the removed range</param>
        ''' <param name="updateFormulasAndReferences">True to require automatic formula/reference updates; false to require formulas/references to remain unchanged. Engines must throw <see cref="NotSupportedException"/> when they cannot provide the requested behavior.</param>
        Public MustOverride Sub RemoveCells(sheetName As String, rowIndex As Integer, columnIndex As Integer, rows As Integer, columns As Integer, shiftDirection As CellRemoveShiftDirection, updateFormulasAndReferences As Boolean)

        ''' <summary>Renames a worksheet.</summary>
        ''' <param name="sheetName">Current name of the worksheet.</param>
        ''' <param name="newSheetName">New name of the worksheet.</param>
        ''' <param name="updateFormulasAndReferences">True to require automatic formula and reference updates. False to require existing formulas and references to remain unchanged.</param>
        ''' <exception cref="NotSupportedException">The engine does not support renaming worksheets with the requested formula and reference behavior.</exception>
        Public Overridable Sub RenameWorksheet(sheetName As String, newSheetName As String, updateFormulasAndReferences As Boolean)
            Throw New NotSupportedException(Me.EngineName & " doesn't support renaming worksheets.")
        End Sub

        ''' <summary>
        ''' Removes a sheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <remarks>Engines that support removing the last visible sheet keep the workbook open. Saving such a workbook adds an empty visible worksheet. Microsoft Excel applies its native worksheet deletion rules.</remarks>
        Public MustOverride Sub RemoveSheet(sheetName As String)

        ''' <summary>
        ''' Adds a worksheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to add.</param>
        Public Sub AddSheet(sheetName As String)
            Me.AddSheet(sheetName, Nothing)
        End Sub

        ''' <summary>
        ''' Adds a worksheet before another worksheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to add.</param>
        ''' <param name="beforeSheetName">Name of the worksheet before which the new worksheet is inserted, or <see langword="Nothing"/> to append it.</param>
        Public MustOverride Sub AddSheet(sheetName As String, beforeSheetName As String)

        ''' <summary>
        ''' Determines whether a cell contains empty content.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based index</param>
        ''' <param name="columnIndex">Zero-based index</param>
        ''' <returns><see langword="True"/> if the cell is empty; otherwise, <see langword="False"/>.</returns>
        Public MustOverride Function IsEmptyCell(sheetName As String, ByVal rowIndex As Integer, ByVal columnIndex As Integer) As Boolean

        ''' <summary>
        ''' Determines whether a cell contains empty content.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        ''' <returns><see langword="True"/> if the cell is empty; otherwise, <see langword="False"/>.</returns>
        Public Function IsEmptyCell(cell As ExcelCell) As Boolean
            If cell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(cell)
            Return Me.IsEmptyCell(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <summary>
        ''' Recalculates everything.
        ''' </summary>
        Public Sub RecalculateAll()
            If SerializeWorkbookOperations Then WorkbookApplicationCallback.ThrowIfActive()
            SyncLock WorkbookSaveLock
                    Me.RecalculateAllInternal()
                    Me.RecalculationRequired = False
            End SyncLock
        End Sub

        ''' <summary>
        ''' Recalculates everything.
        ''' </summary>
        Protected MustOverride Sub RecalculateAllInternal()

        ''' <summary>
        ''' Recalculates all cells of a sheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        Public MustOverride Sub RecalculateSheet(sheetName As String)

        ''' <summary>
        ''' Recalculates a cell based on its formula.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        Public Sub RecalculateCell(cell As ExcelCell)
            If cell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(cell)
            Me.RecalculateCell(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Sub

        ''' <summary>
        ''' Recalculates a cell based on its formula.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">zero-based row number</param>
        ''' <param name="columnIndex">zero-based column number</param>
        Public Sub RecalculateCell(sheetName As String, rowIndex As Integer, columnIndex As Integer)
            If sheetName = Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            Me.RecalculateCell(sheetName, rowIndex, columnIndex, True)
        End Sub

        ''' <summary>
        ''' Recalculates a cell based on its formula.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">zero-based row number</param>
        ''' <param name="columnIndex">zero-based column number</param>
        ''' <param name="throwExceptionOnCalculationError">Whether calculation errors are reported as exceptions.</param>
        Public MustOverride Sub RecalculateCell(sheetName As String, rowIndex As Integer, columnIndex As Integer, throwExceptionOnCalculationError As Boolean)

        ''' <summary>
        ''' Try to lookup the cell's value to a string anyhow.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        ''' <returns>The formatted display text of the cell.</returns>
        Public MustOverride Function LookupCellFormattedText(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String

        ''' <summary>
        ''' Try to lookup the cell's value to a string anyhow.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        ''' <returns>The formatted display text of the cell.</returns>
        Public Function LookupCellFormattedText(cell As ExcelCell) As String
            If cell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(cell)
            Return Me.LookupCellFormattedText(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <summary>
        ''' Reads the cell format string.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        ''' <returns>The cell format.</returns>
        Public MustOverride Function LookupCellFormat(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String

        ''' <summary>
        ''' Reads the cell format string.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        ''' <returns>The cell format.</returns>
        Public Function LookupCellFormat(cell As ExcelCell) As String
            If cell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(cell)
            Return Me.LookupCellFormat(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <summary>
        ''' Unprotects all sheets.
        ''' </summary>
        Public Sub UnprotectSheets()
            Using LockWorkbookOperation()
                For Each sheetName As String In Me.SheetNames
                    Me.UnprotectSheet(sheetName)
                Next
            End Using
        End Sub

        ''' <summary>
        ''' Unprotects all sheets.
        ''' </summary>
        Public Sub UnhideSheets()
            Using LockWorkbookOperation()
                For Each sheetName As String In Me.SheetNames
                    Me.UnhideSheet(sheetName)
                Next
            End Using
        End Sub

        ''' <summary>
        ''' Unprotects selected sheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        Public MustOverride Sub UnprotectSheet(sheetName As String)

        ''' <summary>
        ''' Defines worksheet protection levels.
        ''' </summary>
        Public Enum ProtectionLevel As Byte
            ''' <summary>
            ''' Selects all cells, edit unlocked cells.
            ''' </summary>
            Standard = 20
            ''' <summary>
            ''' Selects and edit unlocked cells.
            ''' </summary>
            SelectAndEditUnlockedCellsOnly = 100
            ''' <summary>
            ''' Selects all cells, edit unlocked cells, insert/remove rows.
            ''' </summary>
            StandardWithInsertDeleteRows = 18
            ''' <summary>
            ''' Selects unlocked and locked cells, edit their formulas/cell content, but never edit formattings, objects, row set, column set, pivot/charts, insert links or anything similar.
            ''' </summary>
            SelectAndEditAllCellsButNoFurtherEditing = 101
            ''' <summary>
            ''' No selection of unlocked or locked cells, and never review/edit their formulas/cell content, formattings, objects, row set, column set, pivot/charts, insert links or anything similar.
            ''' </summary>
            SelectNoCellsAndNoEditing = 200
        End Enum

        ''' <summary>
        ''' Protects selected sheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="level">Error reporting level.</param>
        Public MustOverride Sub ProtectSheet(sheetName As String, level As ProtectionLevel)

        ''' <summary>
        ''' Gets whether a sheet is protected.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns><see langword="True"/> if the worksheet is protected; otherwise, <see langword="False"/>.</returns>
        Public MustOverride Function IsProtectedSheet(sheetName As String) As Boolean

        ''' <summary>
        ''' Unprotects selected sheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        Public MustOverride Sub UnhideSheet(sheetName As String)

        ''' <summary>
        ''' Protects selected sheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        Public Sub HideSheet(sheetName As String)
            Me.HideSheet(sheetName, True)
        End Sub

        ''' <summary>
        ''' Protects selected sheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="stronglyHide">Whether the worksheet is hidden so it cannot be shown through the Excel user interface.</param>
        Public MustOverride Sub HideSheet(sheetName As String, stronglyHide As Boolean)

        ''' <summary>
        ''' Gets whether a sheet is protected.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns><see langword="True"/> if the worksheet is hidden; otherwise, <see langword="False"/>.</returns>
        Public MustOverride Function IsHiddenSheet(sheetName As String) As Boolean

        ''' <summary>
        ''' Defines which worksheet content is returned in a sheet content matrix.
        ''' </summary>
        Public Enum MatrixContent As Byte
            ''' <summary>
            ''' Static values only.
            ''' </summary>
            StaticValues = 0
            ''' <summary>
            ''' Formulas only.
            ''' </summary>
            Formulas = 1
            ''' <summary>
            ''' Values of locked cells only.
            ''' </summary>
            ValuesOfLockedCells = 2
            ''' <summary>
            ''' Values of unlocked cells only.
            ''' </summary>
            ValuesOfUnlockedCells = 6
            ''' <summary>
            ''' The cell's formula or the cell's value.
            ''' </summary>
            FormulaOrFormattedText = 3
            ''' <summary>
            ''' Static values or the value of the last calculation in case of a formula.
            ''' </summary>
            StaticOrCalculatedValues = 4
            ''' <summary>
            ''' Static values or the value of the last calculation in case of a formula.
            ''' </summary>
            FormattedText = 5
            ''' <summary>
            ''' Errors only.
            ''' </summary>
            Errors = 7
        End Enum

        ''' <summary>
        ''' Reads worksheet content into a text table matrix.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to read.</param>
        ''' <param name="contentType">Type of worksheet content to include.</param>
        ''' <returns>Text table containing the requested worksheet content.</returns>
        Public Function SheetContentMatrix(sheetName As String, contentType As MatrixContent) As TextTable
            Using LockWorkbookOperation()
                Dim Result As New TextTable
                Result.AddColumns(Me.LookupLastContentColumnIndex(sheetName) + 1)
                Result.AddRows(Me.LookupLastContentRowIndex(sheetName) + 1)
                For MyRowCounter As Integer = 0 To Result.RowCount - 1
                    For MyColCounter As Integer = 0 To Result.ColumnCount - 1
                        Select Case contentType
                            Case MatrixContent.StaticValues
                                If Me.LookupCellFormula(sheetName, MyRowCounter, MyColCounter) = Nothing Then
                                    Result.Cell(MyRowCounter, MyColCounter) = Me.LookupCellFormattedText(sheetName, MyRowCounter, MyColCounter)
                                End If
                            Case MatrixContent.Formulas
                                If Me.LookupCellFormula(sheetName, MyRowCounter, MyColCounter) <> Nothing Then
                                    Result.Cell(MyRowCounter, MyColCounter) = "=" & Me.LookupCellFormula(sheetName, MyRowCounter, MyColCounter)
                                End If
                            Case MatrixContent.ValuesOfLockedCells
                                If Me.LookupCellIsLocked(sheetName, MyRowCounter, MyColCounter) Then
                                    Result.Cell(MyRowCounter, MyColCounter) = Me.LookupCellFormattedText(sheetName, MyRowCounter, MyColCounter)
                                End If
                            Case MatrixContent.ValuesOfUnlockedCells
                                If Not Me.LookupCellIsLocked(sheetName, MyRowCounter, MyColCounter) Then
                                    Result.Cell(MyRowCounter, MyColCounter) = Me.LookupCellFormattedText(sheetName, MyRowCounter, MyColCounter)
                                End If
                            Case MatrixContent.FormulaOrFormattedText
                                If Me.LookupCellFormula(sheetName, MyRowCounter, MyColCounter) <> Nothing Then
                                    Result.Cell(MyRowCounter, MyColCounter) = "=" & Me.LookupCellFormula(sheetName, MyRowCounter, MyColCounter)
                                Else
                                    Result.Cell(MyRowCounter, MyColCounter) = Me.LookupCellFormattedText(sheetName, MyRowCounter, MyColCounter)
                                End If
                            Case MatrixContent.StaticOrCalculatedValues
                                Result.Cell(MyRowCounter, MyColCounter) = Me.LookupCellFormattedText(sheetName, MyRowCounter, MyColCounter)
                            Case MatrixContent.FormattedText
                                Result.Cell(MyRowCounter, MyColCounter) = Me.LookupCellFormattedText(sheetName, MyRowCounter, MyColCounter)
                            Case MatrixContent.Errors
                                Result.Cell(MyRowCounter, MyColCounter) = Me.LookupCellErrorValue(sheetName, MyRowCounter, MyColCounter)
                            Case Else
                                Throw New NotImplementedException(contentType.ToString)
                        End Select
                    Next
                Next
                Result.AutoTrim()
                Return Result
            End Using
        End Function

        ''' <inheritdoc cref="LookupCellErrorValue(String, Integer, Integer)"/>
        ''' <param name="cell">Cell to check for errors</param>
        Public Function LookupCellErrorValue(cell As ExcelCell) As String
            If cell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(cell)
            Return Me.LookupCellErrorValue(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <summary>
        ''' Checks for errors in cell.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based row index.</param>
        ''' <param name="columnIndex">Zero-based column index.</param>
        ''' <returns>Null/Nothing is case of no error, otherwise error code as text, e.g. #VALUE!</returns>
        Public MustOverride Function LookupCellErrorValue(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String

        ''' <summary>
        ''' Clears cells.
        ''' </summary>
        ''' <param name="range">Target cell range.</param>
        Public Sub ClearCells(range As ExcelRange)
            Me.ClearCells(range.SheetName, range.AddressStart, range.AddressEnd)
        End Sub

        ''' <summary>
        ''' Clears cells.
        ''' </summary>
        ''' <param name="range">Target cell range.</param>
        ''' <param name="overrideSheetName">Worksheet name to use instead of the name stored in the address, or <see langword="Nothing"/> to keep the stored name.</param>
        Public Sub ClearCells(overrideSheetName As String, range As ExcelRange)
            Dim ClearingRange As ExcelRange = range.Clone
            ClearingRange.SheetName = overrideSheetName
            Me.ClearCells(ClearingRange)
        End Sub

        ''' <summary>
        ''' Clears cells.
        ''' </summary>
        ''' <param name="overrideSheetName">Worksheet name to use instead of the name stored in the address, or <see langword="Nothing"/> to keep the stored name.</param>
        ''' <param name="rangeFirstCell">First cell of the target range.</param>
        ''' <param name="rangeLastCell">Last cell of the target range.</param>
        Public MustOverride Sub ClearCells(overrideSheetName As String, rangeFirstCell As ExcelCell, rangeLastCell As ExcelCell)

        ''' <summary>
        ''' Clears cells.
        ''' </summary>
        ''' <param name="overrideSheetName">Worksheet name to use instead of the name stored in the address, or <see langword="Nothing"/> to keep the stored name.</param>
        ''' <param name="cell">Target cell.</param>
        Public Sub ClearCells(overrideSheetName As String, cell As ExcelCell)
            Me.ClearCells(overrideSheetName, cell, cell)
        End Sub

        ''' <summary>
        ''' Clears cells.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        Public Sub ClearCells(cell As ExcelCell)
            If cell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(cell)
            Me.ClearCells(cell.SheetName, cell, cell)
        End Sub

        ''' <summary>
        ''' Clears cells.
        ''' </summary>
        ''' <param name="rangeFirstCell">First cell of the target range.</param>
        ''' <param name="rangeLastCell">Last cell of the target range.</param>
        Public Sub ClearCells(rangeFirstCell As ExcelCell, rangeLastCell As ExcelCell)
            If rangeFirstCell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(rangeFirstCell)
            If rangeLastCell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(rangeLastCell)
            If rangeFirstCell.SheetName <> rangeLastCell.SheetName Then Throw New ArgumentException("Cells must be member of the same worksheet")
            If rangeFirstCell.SheetName = Nothing Then Throw New ArgumentNullException(NameOf(rangeFirstCell))
            Me.ClearCells(rangeFirstCell.SheetName, rangeFirstCell, rangeLastCell)
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="range">Target cell range.</param>
        ''' <param name="overrideSheetName">Worksheet name to use instead of the name stored in the address, or <see langword="Nothing"/> to keep the stored name.</param>
        Public Sub ClearCellContent(overrideSheetName As String, range As ExcelRange)
            Dim ClearingRange As ExcelRange = range.Clone
            ClearingRange.SheetName = overrideSheetName
            Me.ClearCellContent(ClearingRange)
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="range">Target cell range.</param>
        ''' <param name="overrideSheetName">Worksheet name to use instead of the name stored in the address, or <see langword="Nothing"/> to keep the stored name.</param>
        ''' <param name="onlyIfUnlockedCell">Whether the operation is limited to unlocked cells.</param>
        Public Sub ClearCellContent(overrideSheetName As String, range As ExcelRange, onlyIfUnlockedCell As Boolean)
            Dim ClearingRange As ExcelRange = range.Clone
            ClearingRange.SheetName = overrideSheetName
            Me.ClearCellContent(ClearingRange, onlyIfUnlockedCell)
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        Public Sub ClearCellContent(cell As ExcelCell)
            If cell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(cell)
            Me.WriteCellValue(Of Object)(cell, Nothing)
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="cell">Target cell.</param>
        ''' <param name="onlyIfUnlockedCell">Whether the operation is limited to unlocked cells.</param>
        Public Sub ClearCellContent(cell As ExcelCell, onlyIfUnlockedCell As Boolean)
            Using LockWorkbookOperation()
                If cell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(cell)
                If onlyIfUnlockedCell = False OrElse (onlyIfUnlockedCell = True AndAlso Me.LookupCellIsLocked(cell) = False) Then
                    Me.WriteCellValue(Of Object)(cell, Nothing)
                End If
            End Using
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="overrideSheetName">Worksheet name to use instead of the name stored in the address, or <see langword="Nothing"/> to keep the stored name.</param>
        ''' <param name="rangeFirstCell">First cell of the target range.</param>
        ''' <param name="rangeLastCell">Last cell of the target range.</param>
        Public Sub ClearCellContent(overrideSheetName As String, rangeFirstCell As ExcelCell, rangeLastCell As ExcelCell)
            If overrideSheetName = Nothing Then Throw New ArgumentNullException(NameOf(overrideSheetName))
#Disable Warning IDE0017 ' Initialisierung von Objekten vereinfachen
            Dim TargetRange As New ExcelRange(rangeFirstCell.Clone(ExcelCell.ValueTypes.All), rangeLastCell.Clone(ExcelCell.ValueTypes.All))
#Enable Warning IDE0017 ' Initialisierung von Objekten vereinfachen
            TargetRange.SheetName = overrideSheetName
            Me.ClearCellContent(TargetRange)
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="overrideSheetName">Worksheet name to use instead of the name stored in the address, or <see langword="Nothing"/> to keep the stored name.</param>
        ''' <param name="cell">Target cell.</param>
        ''' <param name="onlyIfUnlockedCell">Whether the operation is limited to unlocked cells.</param>
        Public Sub ClearCellContent(overrideSheetName As String, cell As ExcelCell, onlyIfUnlockedCell As Boolean)
            If overrideSheetName = Nothing Then Throw New ArgumentNullException(NameOf(overrideSheetName))
#Disable Warning IDE0017 ' Initialisierung von Objekten vereinfachen
            Dim TargetRange As New ExcelRange(cell, cell)
#Enable Warning IDE0017 ' Initialisierung von Objekten vereinfachen
            TargetRange.SheetName = overrideSheetName
            Me.ClearCellContent(TargetRange, onlyIfUnlockedCell)
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="overrideSheetName">Worksheet name to use instead of the name stored in the address, or <see langword="Nothing"/> to keep the stored name.</param>
        ''' <param name="rangeFirstCell">First cell of the target range.</param>
        ''' <param name="rangeLastCell">Last cell of the target range.</param>
        ''' <param name="onlyIfUnlockedCell">Whether the operation is limited to unlocked cells.</param>
        Public Sub ClearCellContent(overrideSheetName As String, rangeFirstCell As ExcelCell, rangeLastCell As ExcelCell, onlyIfUnlockedCell As Boolean)
            If overrideSheetName = Nothing Then Throw New ArgumentNullException(NameOf(overrideSheetName))
#Disable Warning IDE0017 ' Initialisierung von Objekten vereinfachen
            Dim TargetRange As New ExcelRange(rangeFirstCell.Clone(ExcelCell.ValueTypes.All), rangeLastCell.Clone(ExcelCell.ValueTypes.All))
#Enable Warning IDE0017 ' Initialisierung von Objekten vereinfachen
            TargetRange.SheetName = overrideSheetName
            Me.ClearCellContent(TargetRange, onlyIfUnlockedCell)
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="rangeFirstCell">First cell of the target range.</param>
        ''' <param name="rangeLastCell">Last cell of the target range.</param>
        Public Sub ClearCellContent(rangeFirstCell As ExcelCell, rangeLastCell As ExcelCell)
            If rangeFirstCell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(rangeFirstCell)
            If rangeLastCell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(rangeLastCell)
            If rangeFirstCell.SheetName <> rangeLastCell.SheetName Then Throw New ArgumentException("Cells must be member of the same worksheet")
            If rangeFirstCell.SheetName = Nothing Then Throw New ArgumentNullException(NameOf(rangeFirstCell))
            Me.ClearCellContent(rangeFirstCell.SheetName, rangeFirstCell, rangeLastCell)
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="rangeFirstCell">First cell of the target range.</param>
        ''' <param name="rangeLastCell">Last cell of the target range.</param>
        ''' <param name="onlyIfUnlockedCell">Whether the operation is limited to unlocked cells.</param>
        Public Sub ClearCellContent(rangeFirstCell As ExcelCell, rangeLastCell As ExcelCell, onlyIfUnlockedCell As Boolean)
            If rangeFirstCell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(rangeFirstCell)
            If rangeLastCell.ValidateFullCellAddressInclSheetName() = False Then Throw New ExcelOps.InvalidCellAddressException(rangeLastCell)
            If rangeFirstCell.SheetName <> rangeLastCell.SheetName Then Throw New ArgumentException("Cells must be member of the same worksheet")
            If rangeFirstCell.SheetName = Nothing Then Throw New ArgumentNullException(NameOf(rangeFirstCell))
            Me.ClearCellContent(rangeFirstCell.SheetName, rangeFirstCell, rangeLastCell, onlyIfUnlockedCell)
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="range">Target cell range.</param>
        Public Sub ClearCellContent(range As ExcelRange)
            Using LockWorkbookOperation()
                For Each cell In range
                    Me.ClearCellContent(cell)
                Next
            End Using
        End Sub

        ''' <summary>
        ''' Clears cell content.
        ''' </summary>
        ''' <param name="range">Target cell range.</param>
        ''' <param name="onlyIfUnlockedCell">Whether the operation is limited to unlocked cells.</param>
        Public Sub ClearCellContent(range As ExcelRange, onlyIfUnlockedCell As Boolean)
            Using LockWorkbookOperation()
                For Each cell In range
                    Me.ClearCellContent(cell, onlyIfUnlockedCell)
                Next
            End Using
        End Sub

        ''' <summary>
        ''' Clears cells.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        Public MustOverride Sub ClearSheet(sheetName As String)

        ''' <summary>
        ''' Gets the currently selected sheet name.
        ''' </summary>
        ''' <returns>The worksheet name.</returns>
        Public MustOverride Function SelectedSheetName() As String

        ''' <summary>
        ''' Selects a worksheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        Public MustOverride Sub SelectSheet(sheetName As String)

        ''' <summary>
        ''' Selects a worksheet.
        ''' </summary>
        ''' <param name="sheetIndex">Zero-based worksheet index.</param>
        Public MustOverride Sub SelectSheet(sheetIndex As Integer)

        ''' <summary>
        ''' Copies worksheet content to another workbook using the engine-specific implementation.
        ''' </summary>
        ''' <param name="sheetName">Name of the source worksheet.</param>
        ''' <param name="targetWorkbook">Target workbook receiving the worksheet content.</param>
        ''' <param name="targetSheetName">Name of the target worksheet.</param>
        Public MustOverride Sub CopySheetContentInternal(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetName As String)

        ''' <summary>Specifies how formula references are handled when copying sheets between workbooks.</summary>
        ''' <remarks>
        ''' Use this option with <see cref="CopySheet(String, ExcelDataOperationsBase, CopyWorksheetFormulaMode)"/> or
        ''' <see cref="CopySheets(IEnumerable(Of String), ExcelDataOperationsBase, CopyWorksheetFormulaMode)"/>.
        ''' It applies to cell formulas and formula-based chart references on supported sheets. Each engine rejects
        ''' an unsupported mode before copying. The <see cref="CopySheetContent(String, ExcelDataOperationsBase, String, CopySheetOption)"/>
        ''' methods have their own reference handling for cell-content copies.
        ''' </remarks>
        Public Enum CopyWorksheetFormulaMode
            ''' <summary>Preserves the identities of referenced sheets by adapting formulas as Microsoft Excel does.</summary>
            ''' <remarks>
            ''' <para>This is the default. The Microsoft Excel engine uses Excel's native whole-sheet copy.</para>
            ''' <list type="bullet">
            ''' <item><description>An unqualified reference such as <c>=A1</c> or <c>=$A$1</c> addresses the copied worksheet.</description></item>
            ''' <item><description>A reference to any sheet copied in the same call uses that sheet's assigned destination name.
            ''' This includes a qualified self-reference. For example, <c>=Data!$A$1</c> becomes <c>='Data (2)'!$A$1</c> if the copy is named <c>Data (2)</c>.</description></item>
            ''' <item><description>A reference to a sheet left in the source becomes an external workbook link, even when the destination already has a sheet with that name.</description></item>
            ''' <item><description>Referenced defined names can be imported with the copies. On a workbook-name collision,
            ''' a sheet-scoped name can preserve the source definition for the copied formulas.</description></item>
            ''' </list>
            ''' <para>Reference text in a string literal, such as <c>=INDIRECT("Data!A1")</c>, keeps its spelling and resolves when evaluated.
            ''' Open XML rejects formula forms it cannot rewrite, including three-dimensional references such as <c>=SUM(Jan:Mar!A1)</c>,
            ''' and rejects copying cell formulas from a workbook with existing external links.</para>
            ''' <para>Open XML can create a link back to a saved source or to an unsaved source attached to the same <c>OpenXmlWorkbookSession</c>.
            ''' In a session, saving an unsaved source resolves its link. Save the destination again to persist the resolved link.</para>
            ''' </remarks>
            ExcelCompatible = 0
            ''' <summary>Preserves the original text of formulas on the copied sheets.</summary>
            ''' <remarks>
            ''' <para>Open XML keeps the stored formula text on compatible worksheets and charts. An unqualified reference
            ''' still addresses the copied sheet. A qualified reference such as <c>=Data!$A$1</c> keeps its spelling and resolves
            ''' to <c>Data</c> in the destination, even if the newly copied sheet is named <c>Data (2)</c>. This also applies to a qualified self-reference.</para>
            ''' <para>Workbook-scoped names resolve using the destination workbook's definitions. Copied sheet-scoped names keep their
            ''' formula text on the new sheet. A missing sheet or name can cause a formula error. Open XML clears copied cell formula results for recalculation.</para>
            ''' <para>The Microsoft Excel engine rejects this mode before creating any copies.</para>
            ''' </remarks>
            PreserveFormulas = 1
        End Enum

        ''' <summary>Appends a copy of a sheet to another workbook and reports its destination name and position.</summary>
        ''' <param name="sheetName">The source sheet name.</param>
        ''' <param name="targetWorkbook">The open destination workbook.</param>
        ''' <param name="formulaMode">Controls reference binding. The default is <see cref="CopyWorksheetFormulaMode.ExcelCompatible"/>.</param>
        ''' <returns>The assigned sheet name and actual zero-based position in the destination workbook.</returns>
        ''' <remarks>
        ''' Copies the whole sheet to a new tab, including supported print settings and related objects. Open both workbooks in the same engine.
        ''' For the Microsoft Excel engine, use the same Excel application instance for both workbooks.
        ''' In the default mode, the copy keeps references to other source worksheets as external links.
        ''' Use <see cref="CopySheets(IEnumerable(Of String), ExcelDataOperationsBase, CopyWorksheetFormulaMode)"/> to copy dependent sheets together.
        ''' </remarks>
        ''' <exception cref="NotSupportedException">The engine does not support the sheet or the requested formula mode.</exception>
        Public Function CopySheet(sheetName As String, targetWorkbook As ExcelDataOperationsBase,
                                  Optional formulaMode As CopyWorksheetFormulaMode = CopyWorksheetFormulaMode.ExcelCompatible) As SheetTransferResult
            Return CopySheets({sheetName}, targetWorkbook, formulaMode).Single()
        End Function

        ''' <inheritdoc cref="CopySheet(String, ExcelDataOperationsBase, CopyWorksheetFormulaMode)"/>
        ''' <summary>Copies a sheet into another workbook at the specified position.</summary>
        ''' <param name="targetSheetIndex">The zero-based insertion index in the full destination tab order. The sheet count appends the copy.</param>
        ''' <exception cref="ArgumentOutOfRangeException">The destination index is outside the range from zero through the sheet count.</exception>
        Public Function CopySheet(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetIndex As Integer,
                                  Optional formulaMode As CopyWorksheetFormulaMode = CopyWorksheetFormulaMode.ExcelCompatible) As SheetTransferResult
            Return CopySheets({sheetName}, targetWorkbook, targetSheetIndex, formulaMode).Single()
        End Function

        ''' <summary>Appends a group of copied sheets to another workbook in one operation.</summary>
        ''' <param name="sheetNames">The source sheet names. A group may include worksheets and chart sheets if the engine supports them.</param>
        ''' <param name="targetWorkbook">The open destination workbook.</param>
        ''' <param name="formulaMode">Controls reference binding. The default is <see cref="CopyWorksheetFormulaMode.ExcelCompatible"/>.</param>
        ''' <returns>The assigned sheet names and positions, in destination tab order.</returns>
        ''' <remarks>
        ''' The sheets are appended as a contiguous group in source workbook order. Open both workbooks in the same engine.
        ''' For the Microsoft Excel engine, use the same Excel application instance for both workbooks.
        ''' With the default mode, transfer related sheets together so references between them point to the copies.
        ''' For example, copying <c>Report</c> and <c>Rates</c> together makes the copied report use the copied rates.
        ''' Copying <c>Report</c> first in a separate call creates a link to the original rates for that formula.
        ''' </remarks>
        ''' <exception cref="NotSupportedException">The engine does not support the group or the requested formula mode.</exception>
        Public Function CopySheets(sheetNames As IEnumerable(Of String), targetWorkbook As ExcelDataOperationsBase,
                                   Optional formulaMode As CopyWorksheetFormulaMode = CopyWorksheetFormulaMode.ExcelCompatible) As IReadOnlyList(Of SheetTransferResult)
            Return TransferSheetsAt(sheetNames, targetWorkbook, Nothing, move:=False, formulaMode:=formulaMode)
        End Function

        ''' <inheritdoc cref="CopySheets(IEnumerable(Of String), ExcelDataOperationsBase, CopyWorksheetFormulaMode)"/>
        ''' <summary>Copies a group of sheets into another workbook at the specified position.</summary>
        ''' <param name="targetSheetIndex">The zero-based insertion index in the full destination tab order. The sheet count appends the group.</param>
        ''' <remarks>
        ''' Inserts the sheets as one contiguous group in source workbook order. In the default mode, references between these sheets bind to the copies using their assigned destination names.
        ''' Open both workbooks in the same engine. For the Microsoft Excel engine, use the same Excel application instance for both workbooks.
        ''' </remarks>
        ''' <exception cref="ArgumentOutOfRangeException">The destination index is outside the range from zero through the sheet count.</exception>
        Public Function CopySheets(sheetNames As IEnumerable(Of String), targetWorkbook As ExcelDataOperationsBase, targetSheetIndex As Integer,
                                   Optional formulaMode As CopyWorksheetFormulaMode = CopyWorksheetFormulaMode.ExcelCompatible) As IReadOnlyList(Of SheetTransferResult)
            Return TransferSheetsAt(sheetNames, targetWorkbook, targetSheetIndex, move:=False, formulaMode:=formulaMode)
        End Function

        ''' <summary>Appends a sheet to another workbook and reports its destination name and position.</summary>
        ''' <param name="sheetName">The source sheet name.</param>
        ''' <param name="targetWorkbook">The open destination workbook.</param>
        ''' <returns>The assigned sheet name and actual zero-based position in the destination workbook.</returns>
        ''' <exception cref="NotSupportedException">The engine does not support moving this sheet.</exception>
        Public Function MoveSheet(sheetName As String, targetWorkbook As ExcelDataOperationsBase) As SheetTransferResult
            Return MoveSheets({sheetName}, targetWorkbook).Single()
        End Function

        ''' <summary>Moves a sheet into another workbook at the specified position.</summary>
        ''' <param name="sheetName">The source sheet name.</param>
        ''' <param name="targetWorkbook">The open destination workbook.</param>
        ''' <param name="targetSheetIndex">The zero-based insertion index in the full destination tab order. The sheet count appends the sheet.</param>
        ''' <returns>The assigned sheet name and actual zero-based position in the destination workbook.</returns>
        ''' <exception cref="ArgumentOutOfRangeException">The destination index is outside the range from zero through the sheet count.</exception>
        ''' <exception cref="NotSupportedException">The engine does not support moving this sheet.</exception>
        Public Function MoveSheet(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetIndex As Integer) As SheetTransferResult
            Return MoveSheets({sheetName}, targetWorkbook, targetSheetIndex).Single()
        End Function

        ''' <summary>Appends a group of sheets to another workbook in one move operation.</summary>
        ''' <param name="sheetNames">The source sheet names. A group may include worksheets and chart sheets if the engine supports them.</param>
        ''' <param name="targetWorkbook">The open destination workbook.</param>
        ''' <returns>The assigned sheet names and positions, in destination tab order.</returns>
        ''' <exception cref="NotSupportedException">The engine does not support moving this group.</exception>
        Public Function MoveSheets(sheetNames As IEnumerable(Of String), targetWorkbook As ExcelDataOperationsBase) As IReadOnlyList(Of SheetTransferResult)
            Return TransferSheetsAt(sheetNames, targetWorkbook, Nothing, move:=True, formulaMode:=CopyWorksheetFormulaMode.ExcelCompatible)
        End Function

        ''' <summary>Moves a group of sheets into another workbook at the specified position.</summary>
        ''' <param name="sheetNames">The source sheet names. A group may include worksheets and chart sheets if the engine supports them.</param>
        ''' <param name="targetWorkbook">The open destination workbook.</param>
        ''' <param name="targetSheetIndex">The zero-based insertion index in the full destination tab order. The sheet count appends the group.</param>
        ''' <returns>The assigned sheet names and positions, in destination tab order.</returns>
        ''' <remarks>The sheets are inserted as one contiguous group in source workbook order, regardless of the order in <paramref name="sheetNames"/>.</remarks>
        ''' <exception cref="ArgumentOutOfRangeException">The destination index is outside the range from zero through the sheet count.</exception>
        ''' <exception cref="NotSupportedException">The engine does not support moving this group.</exception>
        Public Function MoveSheets(sheetNames As IEnumerable(Of String), targetWorkbook As ExcelDataOperationsBase,
                                   targetSheetIndex As Integer) As IReadOnlyList(Of SheetTransferResult)
            Return TransferSheetsAt(sheetNames, targetWorkbook, targetSheetIndex, move:=True, formulaMode:=CopyWorksheetFormulaMode.ExcelCompatible)
        End Function

        Private Function TransferSheetsAt(sheetNames As IEnumerable(Of String), targetWorkbook As ExcelDataOperationsBase,
                                          targetSheetIndex As Integer?, move As Boolean, formulaMode As CopyWorksheetFormulaMode) As IReadOnlyList(Of SheetTransferResult)
            If Not [Enum].IsDefined(GetType(CopyWorksheetFormulaMode), formulaMode) Then Throw New ArgumentOutOfRangeException(NameOf(formulaMode))
            If Not SerializeWorkbookOperations Then
                Return TransferSheetsAtCore(sheetNames, targetWorkbook, targetSheetIndex, move, formulaMode)
            End If

            WorkbookApplicationCallback.ThrowIfActive()
            ValidateSheetTransferArguments(sheetNames, targetWorkbook)
            Dim requested = sheetNames.ToArray()
            Return ExecuteSheetTransferOperation(targetWorkbook, move,
                Function() TransferSheetsAtCore(requested, targetWorkbook, targetSheetIndex, move, formulaMode))
        End Function

        Private Function TransferSheetsAtCore(sheetNames As IEnumerable(Of String), targetWorkbook As ExcelDataOperationsBase,
                                              targetSheetIndex As Integer?, move As Boolean,
                                              formulaMode As CopyWorksheetFormulaMode) As IReadOnlyList(Of SheetTransferResult)
            Dim ordered = ValidateSheetTransfer(sheetNames, targetWorkbook)
            Dim count = targetWorkbook.SheetNames().Count
            Dim index = targetSheetIndex.GetValueOrDefault(count)
            If index < 0 OrElse index > count Then Throw New ArgumentOutOfRangeException(NameOf(targetSheetIndex))
            Dim assigned = TransferSheetsCore(ordered, targetWorkbook, index, move, formulaMode)
            Dim destinationNames = targetWorkbook.SheetNames()
            Return assigned.Select(Function(name) New SheetTransferResult(name, destinationNames.IndexOf(name))).
                OrderBy(Function(result) result.TargetSheetIndex).ToArray()
        End Function

        Private Sub ValidateSheetTransferArguments(sheetNames As IEnumerable(Of String), targetWorkbook As ExcelDataOperationsBase)
            If sheetNames Is Nothing Then Throw New ArgumentNullException(NameOf(sheetNames))
            If targetWorkbook Is Nothing Then Throw New ArgumentNullException(NameOf(targetWorkbook))
            If targetWorkbook Is Me Then Throw New ArgumentException("The destination must be another workbook.", NameOf(targetWorkbook))
        End Sub

        Private Function ValidateSheetTransfer(sheetNames As IEnumerable(Of String), targetWorkbook As ExcelDataOperationsBase) As String()
            ValidateSheetTransferArguments(sheetNames, targetWorkbook)
            If IsClosed OrElse targetWorkbook.IsClosed Then Throw New InvalidOperationException("Both workbooks must be open.")
            Dim requested = sheetNames.ToArray()
            If requested.Length = 0 OrElse requested.Any(AddressOf String.IsNullOrEmpty) OrElse
               requested.Distinct(StringComparer.OrdinalIgnoreCase).Count() <> requested.Length Then
                Throw New ArgumentException("Supply at least one non-empty sheet name with no duplicates.", NameOf(sheetNames))
            End If
            Dim requestedNames As New HashSet(Of String)(requested, StringComparer.OrdinalIgnoreCase)
            Dim ordered = Me.SheetNames().Where(Function(name) requestedNames.Contains(name)).ToArray()
            If ordered.Length <> requested.Length Then Throw New ArgumentException("A requested source sheet does not exist.", NameOf(sheetNames))
            Return ordered
        End Function

        ''' <summary>Transfers sheets using the engine's sheet transfer implementation.</summary>
        ''' <param name="sheetNames">The source sheet names in workbook order.</param>
        ''' <param name="targetWorkbook">The open destination workbook.</param>
        ''' <param name="move">True to move the sheets. False to copy them.</param>
        ''' <param name="formulaMode">The requested formula handling mode.</param>
        ''' <returns>The assigned names in destination sheet order.</returns>
        Protected Overridable Function TransferSheetsCore(sheetNames As IReadOnlyList(Of String), targetWorkbook As ExcelDataOperationsBase,
                                                          move As Boolean, formulaMode As CopyWorksheetFormulaMode) As IReadOnlyList(Of String)
            Throw New NotSupportedException(EngineName & " does not support transferring whole sheets.")
        End Function

        ''' <summary>Transfers sheets to an index in the destination tab order.</summary>
        ''' <param name="sheetNames">The source sheet names in workbook order.</param>
        ''' <param name="targetWorkbook">The open destination workbook.</param>
        ''' <param name="targetSheetIndex">The validated zero-based insertion index in the full destination tab order.</param>
        ''' <param name="move">True to move the sheets. False to copy them.</param>
        ''' <param name="formulaMode">The requested formula handling mode.</param>
        ''' <returns>The assigned names in destination sheet order.</returns>
        Protected Overridable Function TransferSheetsCore(sheetNames As IReadOnlyList(Of String), targetWorkbook As ExcelDataOperationsBase,
                                                          targetSheetIndex As Integer, move As Boolean,
                                                          formulaMode As CopyWorksheetFormulaMode) As IReadOnlyList(Of String)
            If targetSheetIndex <> targetWorkbook.SheetNames().Count Then
                Throw New NotSupportedException(EngineName & " does not support inserting transferred sheets at a specified position.")
            End If
            Return TransferSheetsCore(sheetNames, targetWorkbook, move, formulaMode)
        End Function

        ''' <inheritdoc cref="CopySheetContent(String, ExcelDataOperationsBase, String, CopySheetOption)"/>
        ''' <summary>Copies worksheet content to a new worksheet of the same name in another workbook.</summary>
        Public Sub CopySheetContent(sheetName As String, targetWorkbook As ExcelDataOperationsBase)
            Me.CopySheetContent(sheetName, targetWorkbook, sheetName, CopySheetOption.TargetSheetMustNotExist)
        End Sub

        ''' <summary>Specifies whether a worksheet content copy creates or reuses the destination worksheet.</summary>
        ''' <remarks>See <see cref="CopySheetContent(String, ExcelDataOperationsBase, String, CopySheetOption)"/> for engine-specific formula behavior.</remarks>
        Public Enum CopySheetOption As Byte
            ''' <summary>
            ''' Requires that the target worksheet does not exist before copying.
            ''' </summary>
            TargetSheetMustNotExist = 0
            ''' <summary>
            ''' Requires that the target worksheet exists before copying.
            ''' </summary>
            TargetSheetMustExist = 1
            ''' <summary>
            ''' Creates the target worksheet when it does not exist.
            ''' </summary>
            TargetSheetMightExist = 2
        End Enum

        ''' <summary>Specifies the formula handling for a worksheet content copy.</summary>
        ''' <remarks>Each engine rejects an explicitly requested mode it cannot use.</remarks>
        Public Enum CopySheetContentFormulaMode
            ''' <summary>Uses the standard behavior of the source engine.</summary>
            ''' <remarks>Implicit when the caller omits the mode. Microsoft Excel uses its native cell copy. Open XML uses <see cref="ExcelCompatible"/>. Other engines use their own content-copy implementations and support rules.</remarks>
            EngineDefault = 0
            ''' <summary>Uses Excel-compatible reference binding for cell-content copies.</summary>
            ''' <remarks>Microsoft Excel uses its native cell copy. Open XML links supported sheet-qualified references to the source workbook and keeps unqualified references local to the destination worksheet.</remarks>
            ExcelCompatible = 1
            ''' <summary>Keeps workbook-local worksheet qualifiers and defined-name operands as written.</summary>
            ''' <remarks>Supported by Open XML. References can resolve to worksheets and names in the destination workbook. Supported explicit external sheets retain their workbook links.</remarks>
            PreserveFormulas = 2
        End Enum

        ''' <inheritdoc cref="CopySheetContent(String, ExcelDataOperationsBase, String, CopySheetOption)"/>
        ''' <summary>Copies worksheet content to a worksheet of the same name in another workbook.</summary>
        Public Sub CopySheetContent(sheetName As String, targetWorkbook As ExcelDataOperationsBase, copyOption As CopySheetOption)
            Me.CopySheetContent(sheetName, targetWorkbook, sheetName, copyOption)
        End Sub

        ''' <summary>Copies worksheet content to a named worksheet in another workbook.</summary>
        ''' <param name="sheetName">Name of the source worksheet.</param>
        ''' <param name="targetWorkbook">Target workbook receiving the worksheet content.</param>
        ''' <param name="targetSheetName">Name of the target worksheet.</param>
        ''' <param name="copyOption">Option defining how the target worksheet is handled.</param>
        ''' <remarks>
        ''' <para>This overload selects <see cref="CopySheetContentFormulaMode.EngineDefault"/>.
        ''' Microsoft Excel uses <c>Cells.Copy</c> with both workbooks open in the same Excel application instance.
        ''' Open XML follows Excel's formula binding for supported references and retains a reused destination sheet's print layout and header and footer pictures.
        ''' ClosedXML uses its range copy. The EPPlus engines do not support this content-copy operation.</para>
        ''' <list type="table">
        ''' <listheader><term>Reference in the source</term><description>Formula behavior after copying</description></listheader>
        ''' <item><term>Unqualified cell reference, such as <c>=$A$1</c></term><description>Excel and Open XML address the cell in the destination worksheet. The <c>$</c> marks an absolute coordinate.</description></item>
        ''' <item><term>Direct sheet reference, such as <c>=Inputs!A1</c> or <c>=Rates!$A$1</c></term><description>Excel and Open XML create a link to the source workbook, including for a qualified self-reference and when the destination has a sheet of the same name.</description></item>
        ''' <item><term>Direct three-dimensional reference, such as <c>=SUM(Jan:Mar!A1)</c></term><description>Excel and Open XML link the sheet span to the source workbook.</description></item>
        ''' <item><term>Reference text, such as <c>=INDIRECT("Rates!A1")</c></term><description>Excel and Open XML preserve reference text inside a string for evaluation in the destination.</description></item>
        ''' <item><term>Unqualified defined name, such as <c>=TaxRate</c></term><description>Excel and Open XML can reuse a destination definition or import a supported source definition, depending on scope and name collisions. An imported definition can refer back to the source workbook.</description></item>
        ''' <item><term>Explicit external workbook reference</term><description>Excel and Open XML can make a link to the destination workbook local. Supported links to other workbooks retain their original binding.</description></item>
        ''' </list>
        ''' <para>When Excel creates a link to an unsaved source, it can initially use the source's temporary workbook name.
        ''' Save the source and then save the destination again to persist the resolved link.
        ''' Open XML requires a saved source or a shared workbook session when the copy adds a link to the source.</para>
        ''' <para>Open XML rejects structured references, sheet-qualified defined names and external workbook defined names in this mode.
        ''' Use <see cref="CopySheetContentFormulaMode.PreserveFormulas"/> to retain workbook-local qualifiers as written.
        ''' For explicit binding to renamed destination worksheets in Open XML, use
        ''' <see cref="CopySheetContent(String, ExcelDataOperationsBase, String, CopySheetOption, IReadOnlyDictionary(Of String, String))"/>.</para>
        ''' </remarks>
        Public Sub CopySheetContent(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetName As String, copyOption As CopySheetOption)
            CopySheetContent(sheetName, targetWorkbook, targetSheetName, copyOption, CopySheetContentFormulaMode.EngineDefault)
        End Sub

        ''' <inheritdoc cref="CopySheetContent(String, ExcelDataOperationsBase, String, CopySheetOption)"/>
        ''' <param name="formulaMode">The formula handling mode. <see cref="CopySheetContentFormulaMode.EngineDefault"/> is equivalent to omitting the mode.</param>
        ''' <exception cref="ArgumentOutOfRangeException"><paramref name="formulaMode"/> is not a defined mode.</exception>
        ''' <exception cref="NotSupportedException">The engine does not support the explicit mode or the copied content.</exception>
        Public Sub CopySheetContent(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetName As String,
                                    copyOption As CopySheetOption, formulaMode As CopySheetContentFormulaMode)
            ValidateSheetContentCopyArguments(sheetName, targetWorkbook)
            If Not [Enum].IsDefined(GetType(CopySheetContentFormulaMode), formulaMode) Then Throw New ArgumentOutOfRangeException(NameOf(formulaMode))
            If formulaMode <> CopySheetContentFormulaMode.EngineDefault Then
                CopySheetContentWithFormulaModeCore(sheetName, targetWorkbook, targetSheetName, copyOption, formulaMode)
                Return
            End If
            If TryCopySheetContentCore(sheetName, targetWorkbook, targetSheetName, copyOption) Then Return
            Select Case copyOption
                Case CopySheetOption.TargetSheetMustNotExist
                    If targetWorkbook.SheetNames.Contains(targetSheetName) = True Then Throw New InvalidOperationException("Target workbook must not contain worksheet """ & sheetName & """")
                    targetWorkbook.AddSheet(targetSheetName)
                Case CopySheetOption.TargetSheetMustExist
                    If targetWorkbook.SheetNames.Contains(targetSheetName) = False Then Throw New InvalidOperationException("Target workbook must contain worksheet """ & sheetName & """")
                Case CopySheetOption.TargetSheetMightExist
                    If targetWorkbook.SheetNames.Contains(targetSheetName) = False Then
                        targetWorkbook.AddSheet(targetSheetName)
                    End If
                Case Else
                    Throw New ArgumentException("Invalid copyOption " & copyOption.ToString, NameOf(copyOption))
            End Select
            If Me.GetType IsNot targetWorkbook.GetType Then Throw New NotSupportedException("Excel engines must be the same for source and target workbook for copying worksheets")
            targetWorkbook.ClearSheet(targetSheetName)
            Me.CopySheetContentInternal(sheetName, targetWorkbook, targetSheetName)
        End Sub

        ''' <inheritdoc cref="CopySheetContent(String, ExcelDataOperationsBase, String, CopySheetOption, CopySheetContentFormulaMode)"/>
        ''' <remarks>Handles a mode explicitly requested by the caller. The base implementation rejects the request before changing either workbook.</remarks>
        Protected Overridable Sub CopySheetContentWithFormulaModeCore(sheetName As String, targetWorkbook As ExcelDataOperationsBase,
                                                                      targetSheetName As String, copyOption As CopySheetOption,
                                                                      formulaMode As CopySheetContentFormulaMode)
            Throw New NotSupportedException(EngineName & " does not support the requested formula mode when copying worksheet content.")
        End Sub

        ''' <summary>Copies worksheet content and binds its mapped references to worksheets in the destination workbook.</summary>
        ''' <param name="sheetName">The source worksheet name.</param>
        ''' <param name="targetWorkbook">The open destination workbook.</param>
        ''' <param name="targetSheetName">The name of the worksheet receiving the content.</param>
        ''' <param name="copyOption">Controls whether the destination worksheet is created or reused.</param>
        ''' <param name="sheetNameMap">Maps other source worksheet names to destination worksheet names. The current source worksheet maps to <paramref name="targetSheetName"/> automatically.</param>
        ''' <remarks>
        ''' <para>Supported by the Open XML engine. Sheet names are matched without regard to case. Supply the same map for related copies so formulas can reference worksheets created or populated by a later call. Create all referenced worksheets before recalculating.</para>
        ''' <para>For example, copying a formula <c>='Source Rates'!$A$1*2</c> with <c>Source Rates</c> mapped to <c>Target Rates</c> writes <c>='Target Rates'!$A$1*2</c>. Unqualified references stay local to the destination worksheet. A reused worksheet retains its print layout and header and footer pictures.</para>
        ''' <para>The engine rewrites supported direct references in cell formulas and conditional formatting. Unmapped source worksheets, defined names, three-dimensional references, structured references, and dynamic text references created with <c>INDIRECT</c> are unsupported in this mode. Supported explicit links to other workbooks retain their workbook binding; links to the source follow the map, and links to the destination become local.</para>
        ''' </remarks>
        ''' <exception cref="NotSupportedException">The engine or the references in the copied worksheet do not support mapped copying. The copy is rejected before changing the destination.</exception>
        ''' <exception cref="ArgumentException">The sheet name map is invalid or maps the current worksheet to a different name from <paramref name="targetSheetName"/>.</exception>
        Public Sub CopySheetContent(sheetName As String, targetWorkbook As ExcelDataOperationsBase, targetSheetName As String,
                                    copyOption As CopySheetOption, sheetNameMap As IReadOnlyDictionary(Of String, String))
            ValidateSheetContentCopyArguments(sheetName, targetWorkbook)
            If sheetNameMap Is Nothing Then Throw New ArgumentNullException(NameOf(sheetNameMap))
            CopySheetContentWithMappingCore(sheetName, targetWorkbook, targetSheetName, copyOption, sheetNameMap)
        End Sub

        Private Sub ValidateSheetContentCopyArguments(sheetName As String, targetWorkbook As ExcelDataOperationsBase)
            If sheetName Is Nothing Then Throw New ArgumentNullException(NameOf(sheetName))
            If targetWorkbook Is Nothing Then Throw New ArgumentNullException(NameOf(targetWorkbook))
            If targetWorkbook Is Me Then Throw New ArgumentException("Must be another workbook", NameOf(targetWorkbook))
        End Sub

        ''' <inheritdoc cref="CopySheetContent(String, ExcelDataOperationsBase, String, CopySheetOption, IReadOnlyDictionary(Of String, String))"/>
        Protected Overridable Sub CopySheetContentWithMappingCore(sheetName As String, targetWorkbook As ExcelDataOperationsBase,
                                                                  targetSheetName As String, copyOption As CopySheetOption,
                                                                  sheetNameMap As IReadOnlyDictionary(Of String, String))
            Throw New NotSupportedException(EngineName & " does not support mapping worksheet references when copying worksheet content.")
        End Sub

        ''' <summary>Attempts to copy worksheet content using a single engine-specific operation.</summary>
        ''' <param name="sheetName">The source worksheet.</param>
        ''' <param name="targetWorkbook">The workbook receiving the content.</param>
        ''' <param name="targetSheetName">The destination worksheet.</param>
        ''' <param name="copyOption">Specifies whether the destination worksheet is required or created.</param>
        ''' <returns>True if the copy completed. False delegates to the existing copy workflow.</returns>
        Protected Overridable Function TryCopySheetContentCore(sheetName As String, targetWorkbook As ExcelDataOperationsBase,
                                                              targetSheetName As String, copyOption As CopySheetOption) As Boolean
            Return False
        End Function

        ''' <summary>
        ''' Gets all formulas of all workbook sheets.
        ''' </summary>
        ''' <returns>List of cells containing formulas.</returns>
        Public Function AllFormulasOfWorkbook() As List(Of TextTableCell)
            Using LockWorkbookOperation()
                Dim Result As New List(Of TextTableCell)
                Dim Sheets As List(Of String) = Me.SheetNames
                For MyCounter As Integer = 0 To Sheets.Count - 1
                    Dim FoundFormulas As IEnumerable(Of TextTableCell) = Me.SheetContentMatrix(Sheets(MyCounter), ExcelDataOperationsBase.MatrixContent.Formulas).ToCellValuesList(Sheets(MyCounter))
                    Result.AddRange(FoundFormulas)
                Next
                Return Result
            End Using
        End Function

        ''' <inheritdoc cref="SelectCell(ExcelCell)"/>
        ''' <param name="sheetName">Name of the worksheet containing the cell</param>
        ''' <param name="rowIndex">Zero-based row index</param>
        ''' <param name="columnIndex">Zero-based column index</param>
        Public Sub SelectCell(sheetName As String, rowIndex As Integer, columnIndex As Integer)
            Me.SelectCell(New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All))
        End Sub

        ''' <summary>
        ''' Selects a cell.
        ''' </summary>
        ''' <param name="cell">Cell to select</param>
        Public MustOverride Sub SelectCell(cell As ExcelCell)

        ''' <summary>
        ''' Selects a cell (without selecting the sheet).
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="specialCell">Special cell category to locate.</param>
        Public Sub SelectCell(sheetName As String, specialCell As ExcelDataOperationsBase.SpecialCells)
            Using LockWorkbookOperation()
                Select Case specialCell
                    Case ExcelDataOperationsBase.SpecialCells.FirstCell
                        Me.SelectCell(New ExcelCell(sheetName, "A1", ExcelCell.ValueTypes.All))
                    Case ExcelDataOperationsBase.SpecialCells.LastContentCell
                        Me.SelectCell(Me.LookupLastContentCell(sheetName))
                    Case ExcelDataOperationsBase.SpecialCells.LastCell
                        Me.SelectCell(Me.LookupLastCell(sheetName))
                    Case ExcelDataOperationsBase.SpecialCells.FirstUnlockedCell
                        Me.SelectCell(Me.LookupFirstUnlockedCell(sheetName))
                    Case SpecialCells.FirstUnlockedCellOrFirstCell
                        Me.SelectCell(Me.LookupFirstUnlockedCellOrFirstCell(sheetName))
                    Case Else
                        Throw New ArgumentOutOfRangeException(NameOf(specialCell))
                End Select
            End Using
        End Sub

        ''' <summary>
        ''' In all sheets, set the active cell to the top position.
        ''' </summary>
        Public Sub SelectFirstUnlockedCellOrFirstCellInAllSheets()
            Using LockWorkbookOperation()
                For Each SheetName As String In Me.SheetNames
                    Me.SelectCell(SheetName, SpecialCells.FirstUnlockedCellOrFirstCell)
                Next
            End Using
        End Sub

        ''' <summary>
        ''' Defines predefined cell positions for cell selection.
        ''' </summary>
        Public Enum SpecialCells As Byte
            ''' <summary>
            ''' The first worksheet cell.
            ''' </summary>
            FirstCell = 0
            ''' <summary>
            ''' The first unlocked worksheet cell.
            ''' </summary>
            FirstUnlockedCell = 1
            ''' <summary>
            ''' The last worksheet cell containing content.
            ''' </summary>
            LastContentCell = 2
            ''' <summary>
            ''' The bottom-right corner of the worksheet's used range.
            ''' </summary>
            LastCell = 3
            ''' <summary>
            ''' The first unlocked worksheet cell, or the first worksheet cell when no unlocked cell exists.
            ''' </summary>
            FirstUnlockedCellOrFirstCell = 4
        End Enum

        ''' <inheritdoc/>
        Public Overrides Function ToString() As String
            Return "FileName=" & System.IO.Path.GetFileName(Me.FilePath) & "; ExcelEngine=" & Me.EngineName
        End Function

        ''' <summary>
        ''' Gets the Excel engine name.
        ''' </summary>
        ''' <value>The display name of the Excel engine.</value>
        Public MustOverride ReadOnly Property EngineName As String

        ''' <summary>
        ''' Reads formatted worksheet text into a text table.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to read.</param>
        ''' <returns>Text table containing the formatted worksheet text.</returns>
        Public Function ReadSheetToUITable(sheetName As String) As TextTable
            Using LockWorkbookOperation()
                Dim LastCell As ExcelCell = Me.LookupLastCell(sheetName)
                Dim Result As New TextTable()
                Result.AddColumns(LastCell.ColumnIndex + 1)
                Result.AddRows(LastCell.RowIndex + 1)
                For RowCounter As Integer = 0 To LastCell.RowIndex
                    For ColCounter As Integer = 0 To LastCell.ColumnIndex
                        Result.Cell(RowCounter, ColCounter) = Me.LookupCellFormattedText(sheetName, RowCounter, ColCounter)
                    Next
                Next
                Return Result
            End Using
        End Function

        ''' <summary>
        ''' Gets whether the workbook contains a VBA project.
        ''' </summary>
        ''' <value>Whether the workbook contains a VBA project.</value>
        Public MustOverride ReadOnly Property HasVbaProject As Boolean

        ''' <summary>
        ''' Removes the VBA project from the workbook.
        ''' </summary>
        Public MustOverride Sub RemoveVbaProject()

        ''' <summary>
        ''' Gets whether a worksheet cell belongs to a merged cell range.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet containing the cell.</param>
        ''' <param name="rowIndex">Zero-based row index of the cell.</param>
        ''' <param name="columnIndex">Zero-based column index of the cell.</param>
        ''' <returns><see langword="True"/> when the cell belongs to a merged cell range; otherwise, <see langword="False"/>.</returns>
        Public MustOverride Function IsMergedCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean

        ''' <summary>
        ''' Gets whether a cell belongs to a merged cell range.
        ''' </summary>
        ''' <param name="cell">Cell to inspect.</param>
        ''' <returns><see langword="True"/> when the cell belongs to a merged cell range; otherwise, <see langword="False"/>.</returns>
        Public Function IsMergedCell(cell As ExcelCell) As Boolean
            Return IsMergedCell(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Function

        ''' <summary>
        ''' Unmerges the merged cell range containing a worksheet cell.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet containing the cell.</param>
        ''' <param name="rowIndex">Zero-based row index of the cell.</param>
        ''' <param name="columnIndex">Zero-based column index of the cell.</param>
        Public MustOverride Sub UnMergeCells(sheetName As String, rowIndex As Integer, columnIndex As Integer)

        ''' <summary>
        ''' Unmerges the merged cell range containing a cell.
        ''' </summary>
        ''' <param name="cell">Cell inside the merged cell range to unmerge.</param>
        Public Sub UnMergeCell(cell As ExcelCell)
            UnMergeCells(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
        End Sub

        ''' <summary>
        ''' Merges a rectangular worksheet cell range.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet containing the range.</param>
        ''' <param name="fromRowIndex">Zero-based row index of the upper-left range cell.</param>
        ''' <param name="fromColumnIndex">Zero-based column index of the upper-left range cell.</param>
        ''' <param name="toRowIndex">Zero-based row index of the lower-right range cell.</param>
        ''' <param name="toColumnIndex">Zero-based column index of the lower-right range cell.</param>
        Public MustOverride Sub MergeCells(sheetName As String, fromRowIndex As Integer, fromColumnIndex As Integer, toRowIndex As Integer, toColumnIndex As Integer)

        ''' <summary>
        ''' Merges a rectangular worksheet cell range.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet containing the range.</param>
        ''' <param name="cells">Cell range to merge.</param>
        Public Sub MergeCells(sheetName As String, cells As ExcelRange)
            Me.MergeCells(sheetName, cells.AddressStart.RowIndex, cells.AddressStart.ColumnIndex, cells.AddressEnd.RowIndex, cells.AddressEnd.ColumnIndex)
        End Sub

        ''' <summary>
        ''' Gets all merged cell ranges of a worksheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to inspect.</param>
        ''' <returns>List of merged cell ranges.</returns>
        Protected Friend MustOverride Function MergedCells(sheetName As String) As List(Of ExcelOps.ExcelRange)

        ''' <summary>
        ''' Finds the lower-right cell of the last non-empty merged range.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to inspect.</param>
        ''' <returns>Lower-right cell of the last non-empty merged range, or <see langword="Nothing"/> when no matching range exists.</returns>
        Protected Overridable Function FindLastMergedCellNonEmpty(sheetName As String) As ExcelOps.ExcelCell
            Dim Result As ExcelCell = Nothing
            Dim AllMergedCells = Me.MergedCells(sheetName)
            For MyCounter As Integer = 0 To AllMergedCells.Count - 1
                If IsEmptyCell(AllMergedCells(MyCounter).AddressStart) = False Then
                    If Result Is Nothing Then
                        Result = AllMergedCells(MyCounter).AddressEnd
                    Else
                        Result = Tools.CombineCellAddresses(Result, AllMergedCells(MyCounter).AddressEnd, Tools.CellAddressCombineMode.RightLowerCorner)
                    End If
                End If
            Next
            Return Result
        End Function

        ''' <summary>
        ''' Finds the lower-right cell of the last merged range.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to inspect.</param>
        ''' <returns>Lower-right cell of the last merged range, or <see langword="Nothing"/> when no merged range exists.</returns>
        Protected Function FindLastMergedCell(sheetName As String) As ExcelOps.ExcelCell
            Dim Result As ExcelCell = Nothing
            Dim AllMergedCells = MergedCells(sheetName)
            For MyCounter As Integer = 0 To AllMergedCells.Count - 1
                If Result Is Nothing Then
                    Result = AllMergedCells(MyCounter).AddressEnd
                Else
                    Result = Tools.CombineCellAddresses(Result, AllMergedCells(MyCounter).AddressEnd, Tools.CellAddressCombineMode.RightLowerCorner)
                End If
            Next
            Return Result
        End Function

        ''' <summary>
        ''' Automatically adjusts the widths of all worksheet columns.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to adjust.</param>
        Public MustOverride Sub AutoFitColumns(sheetName As String)

        ''' <summary>
        ''' Automatically adjusts the widths of all worksheet columns.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to adjust.</param>
        ''' <param name="minimumWidth">Minimum column width to apply.</param>
        Public MustOverride Sub AutoFitColumns(sheetName As String, minimumWidth As Double)

        ''' <summary>
        ''' Automatically adjusts the width of a worksheet column.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to adjust.</param>
        ''' <param name="columnIndex">Zero-based index of the column to adjust.</param>
        Public MustOverride Sub AutoFitColumns(sheetName As String, columnIndex As Integer)

        ''' <summary>
        ''' Automatically adjusts the width of a worksheet column.
        ''' </summary>
        ''' <param name="sheetName">Name of the worksheet to adjust.</param>
        ''' <param name="columnIndex">Zero-based index of the column to adjust.</param>
        ''' <param name="minimumWidth">Minimum column width to apply.</param>
        Public MustOverride Sub AutoFitColumns(sheetName As String, columnIndex As Integer, minimumWidth As Double)

        ''' <summary>
        ''' Exports a chart sheet as an image.
        ''' </summary>
        ''' <param name="chartSheetName">Name of the chart sheet to export.</param>
        ''' <returns>Image containing the chart sheet.</returns>
        Public MustOverride Function ExportChartSheetImage(chartSheetName As String) As System.Drawing.Image

        ''' <summary>
        ''' Exports worksheet charts as images.
        ''' </summary>
        ''' <param name="workSheetName">Name of the worksheet containing the charts.</param>
        ''' <returns>Images containing the worksheet charts.</returns>
        Public MustOverride Function ExportChartImage(workSheetName As String) As System.Drawing.Image()

        ''' <summary>
        ''' Finds all error cells of a workbook.
        ''' </summary>
        ''' <param name="filterForErrorValues">The error values to find, e.g. "#REF!", "#NAME?", or null/Nothing/0-array for all types of error cells</param>
        ''' <returns>The cells containing errors.</returns>
        ''' <remarks>
        ''' #DIV/0! - This error occurs when you try to divide a number by zero. To fix this error, you can use an IF function to verify that the denominator is zero.
        ''' #NAME? - This error occurs when Excel does not recognize the name of a function or range. To fix this error, check the name and make sure it is spelled correctly.
        ''' #VALUE! - This error occurs when Excel detects an invalid data type. To fix this error, make sure that the data is in the correct form.
        ''' #REF! - This error occurs when a cell refers to an invalid range. To fix this error, check the formula and make sure that all cell references are correct.
        ''' #NUM! - This error occurs when a formula or function has an invalid numeric argument. To fix this error, check the formula and make sure that all arguments are valid.
        ''' </remarks>
        Public Function FindErrorCellsInWorkbook(ParamArray filterForErrorValues As String()) As List(Of ExcelCell)
            Using LockWorkbookOperation()
                Dim Result As New List(Of ExcelCell)
                Dim AllSheets = Me.SheetNames
                For Each SheetName As String In AllSheets
                    Result.AddRange(FindErrorCellsInSheet(SheetName, filterForErrorValues))
                Next
                Return Result
            End Using
        End Function

        ''' <summary>
        ''' Finds all error cells of a sheet.
        ''' </summary>
        ''' <param name="sheetName">Name of sheet</param>
        ''' <param name="filterForErrorValues">The error values to find, e.g. "#REF!", "#NAME?", or null/Nothing/0-array for all types of error cells</param>
        ''' <returns>The cells containing errors.</returns>
        ''' <remarks>
        ''' #DIV/0! - This error occurs when you try to divide a number by zero. To fix this error, you can use an IF function to verify that the denominator is zero.
        ''' #NAME? - This error occurs when Excel does not recognize the name of a function or range. To fix this error, check the name and make sure it is spelled correctly.
        ''' #VALUE! - This error occurs when Excel detects an invalid data type. To fix this error, make sure that the data is in the correct form.
        ''' #REF! - This error occurs when a cell refers to an invalid range. To fix this error, check the formula and make sure that all cell references are correct.
        ''' #NUM! - This error occurs when a formula or function has an invalid numeric argument. To fix this error, check the formula and make sure that all arguments are valid.
        ''' </remarks>
        Public Function FindErrorCellsInSheet(sheetName As String, ParamArray filterForErrorValues As String()) As List(Of ExcelCell)
            Using LockWorkbookOperation()
                Dim Result As New List(Of ExcelCell)
                Dim LastCell = Me.LookupLastCell(sheetName)
                For RowCounter As Integer = 0 To LastCell.RowIndex
                    For ColCounter As Integer = 0 To LastCell.ColumnIndex
                        Dim ErrorValue = Me.LookupCellErrorValue(sheetName, RowCounter, ColCounter)
                        If ErrorValue <> Nothing Then
                            If filterForErrorValues Is Nothing OrElse filterForErrorValues.Length = 0 Then
                                'collect all error cells
                                Result.Add(New ExcelCell(sheetName, RowCounter, ColCounter, ExcelCell.ValueTypes.All))
                            ElseIf filterForErrorValues IsNot Nothing AndAlso filterForErrorValues.Length <> 0 Then
                                'collect specified error values only
                                If Tools.IsOneOf(Of String)(ErrorValue, filterForErrorValues) = True Then
                                    Result.Add(New ExcelCell(sheetName, RowCounter, ColCounter, ExcelCell.ValueTypes.All))
                                End If
                            End If
                        End If
                    Next
                Next
                Return Result
            End Using
        End Function

        ''' <summary>
        ''' Defines Excel sheet types.
        ''' </summary>
        Public Enum ExcelSheetTypes As Byte
            ''' <summary>
            ''' A regular worksheet.
            ''' </summary>
            WorkSheet = 1
            ''' <summary>
            ''' A chart sheet.
            ''' </summary>
            ChartSheet = 2
        End Enum

        ''' <summary>
        ''' Gets the type of a workbook sheet.
        ''' </summary>
        ''' <param name="sheetName">Name of the sheet to inspect.</param>
        ''' <returns>Sheet type.</returns>
        Public Function SheetType(sheetName As String) As ExcelSheetTypes
            Using LockWorkbookOperation()
                If Me.ChartSheetNames.Contains(sheetName) Then
                    Return ExcelSheetTypes.ChartSheet
                Else
                    Return ExcelSheetTypes.WorkSheet
                End If
            End Using
        End Function

        ''' <summary>
        ''' Exports the included workbook sheets to an HTML file.
        ''' </summary>
        ''' <param name="fileName">Path of the target HTML file.</param>
        ''' <param name="options">Non-null options controlling sheet selection, document markup, and navigation.</param>
        ''' <remarks>Writes UTF-8 with a byte order mark and replaces an existing file. Rendering support depends on the engine; EPPlus exports cell tables, not images or charts.</remarks>
        ''' <exception cref="InvalidOperationException">No sheets remain after applying the export filters.</exception>
        ''' <exception cref="NotSupportedException">The engine does not support ExcelOps HTML export.</exception>
        Public Sub ExportWorkbookToHtml(fileName As String, options As HtmlWorkbookExportOptions)
            Dim media As New HtmlExportMedia(options, isFileExport:=True)
            Dim html = BuildHtmlWorkbook(options, media)
            media.WriteFileAsync(fileName, html, useAsync:=False).GetAwaiter().GetResult()
        End Sub

#If Not NETFRAMEWORK Then
        ''' <summary>
        ''' Exports the included workbook sheets to an HTML file using asynchronous file writing.
        ''' </summary>
        ''' <param name="fileName">Path of the target HTML file.</param>
        ''' <param name="options">Options controlling the operation.</param>
        ''' <remarks>
        ''' Generates HTML synchronously, then writes UTF-8 with a byte order mark and replaces an existing file.
        ''' This legacy Async Sub does not return an awaitable task. Exceptions follow Async Sub synchronization-context behavior.
        ''' Rendering support is the same as <see cref="ExportWorkbookToHtml(String, HtmlWorkbookExportOptions)"/>.
        ''' </remarks>
        <Obsolete("Use ExportWorkbookToHtmlFileAsync instead; it returns an awaitable Task.", False)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Async Sub ExportWorkbookToHtmlAsync(fileName As String, options As HtmlWorkbookExportOptions)
            Await ExportWorkbookToHtmlFileAsync(fileName, options)
        End Sub
#End If

        ''' <summary>
        ''' Exports the included workbook sheets to an HTML file with awaitable asynchronous writing.
        ''' </summary>
        ''' <param name="fileName">Path of the target HTML file.</param>
        ''' <param name="options">Non-null options controlling sheet selection, document markup, and navigation.</param>
        ''' <returns>A task that completes after the UTF-8 file has been written and closed.</returns>
        ''' <remarks>
        ''' Generates HTML synchronously, then writes UTF-8 with a byte order mark and replaces an existing file.
        ''' Output matches the synchronous workbook export. Rendering failures occur before opening the target file.
        ''' </remarks>
        ''' <exception cref="ArgumentNullException"><paramref name="options"/> is null.</exception>
        ''' <exception cref="InvalidOperationException">No sheets remain after applying the export filters.</exception>
        ''' <exception cref="NotSupportedException">The engine does not support ExcelOps HTML export.</exception>
        Public Async Function ExportWorkbookToHtmlFileAsync(fileName As String, options As HtmlWorkbookExportOptions) As Task
            Dim media As New HtmlExportMedia(options, isFileExport:=True)
            Dim html = BuildHtmlWorkbook(options, media)
            Await media.WriteFileAsync(fileName, html, useAsync:=True).ConfigureAwait(False)
        End Function

        ''' <summary>
        ''' Generates an HTML document for the included workbook sheets.
        ''' </summary>
        ''' <param name="options">Non-null options controlling sheet selection, document markup, and navigation.</param>
        ''' <returns>A new string builder containing the complete HTML document.</returns>
        ''' <remarks>
        ''' Exports sheets in workbook order, applying sheet-type and hidden-sheet filters.
        ''' Rendering support depends on the engine; EPPlus exports cell tables, not images or charts.
        ''' </remarks>
        ''' <exception cref="InvalidOperationException">No sheets remain after applying the export filters.</exception>
        ''' <exception cref="NotSupportedException">The engine does not support ExcelOps HTML export.</exception>
        Public Function ExportWorkbookToHtml(options As HtmlWorkbookExportOptions) As System.Text.StringBuilder
            Dim media As New HtmlExportMedia(options, isFileExport:=False)
            Dim html = BuildHtmlWorkbook(options, media)
            media.PublishAssets()
            Return html
        End Function

        Private Function BuildHtmlWorkbook(options As HtmlWorkbookExportOptions, media As HtmlExportMedia) As StringBuilder
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
            EnsureHtmlExportSupported()
            ValidateHtmlGraphicOptions(options)
            Dim Result As New StringBuilder(128 * 1024)
            Dim output = CreateHtmlExportWriter(Result, options)
            output.Media = media
            Dim exportSheetNames As List(Of String)
            Dim activeSheetName As String = Nothing
            Dim capturedContents As Action(Of HtmlExportWriter)() = Nothing
            If SerializeWorkbookOperations Then
                Using LockWorkbookOperation()
                    exportSheetNames = GetHtmlExportSheetNames(options)
                    activeSheetName = GetHtmlActiveSheet(exportSheetNames)
                    ValidateFormulaCalculationMode(options.FormulaCalculationMode)
                    capturedContents = exportSheetNames.Select(Function(name) CaptureHtmlSheetContent(name, options, output)).ToArray()
                End Using
                output.AppendLine(options.EffectiveHtmlDocumentHeaderAndBody)
            Else
                output.AppendLine(options.EffectiveHtmlDocumentHeaderAndBody)
                exportSheetNames = GetHtmlExportSheetNames(options)
            End If

            If options.SheetNavigationPosition = HtmlWorkbookExportOptions.SheetNavigationPositions.Top Then
                output.AppendMarkup(Sub(builder) options.GenerateWorkbookSubNavigation(builder, If(capturedContents Is Nothing, exportSheetNames, exportSheetNames.ToList()), options))
            End If

            Dim ExportAnchorNames = HtmlWorkbookExportOptions.CreateUniqueAnchorNames(ExportSheetNames)
            If capturedContents Is Nothing Then activeSheetName = GetHtmlActiveSheet(exportSheetNames)
            For SheetCounter As Integer = 0 To ExportSheetNames.Count - 1
                Dim MySheetName As String = ExportSheetNames(SheetCounter)
                Dim MyAnchorName As String = ExportAnchorNames(SheetCounter)
                Dim IsSelected As Boolean = (MySheetName = ActiveSheetName)
                AppendHtmlSheet(MySheetName, MyAnchorName, IsSelected, output, options, HtmlDocumentExportParts.ContentOnly,
                                If(capturedContents Is Nothing, Nothing, capturedContents(SheetCounter)))
            Next

            If options.SheetNavigationPosition = HtmlWorkbookExportOptions.SheetNavigationPositions.Bottom Then
                output.AppendMarkup(Sub(builder) options.GenerateWorkbookSubNavigation(builder, If(capturedContents Is Nothing, exportSheetNames, exportSheetNames.ToList()), options))
            End If

            output.AppendLine().AppendLine(options.EffectiveHtmlDocumentEnd)
            Return Result
        End Function

        Private Function GetHtmlExportSheetNames(options As HtmlWorkbookExportOptions) As List(Of String)
            Dim ExportSheetNames As New List(Of String)
            For Each MySheetName As String In SheetNames()
                Dim DoExport = False
                If Me.SheetType(MySheetName) = ExcelSheetTypes.ChartSheet AndAlso options.ExportChartSheets = True Then
                    DoExport = True
                ElseIf Me.SheetType(MySheetName) = ExcelSheetTypes.WorkSheet AndAlso options.ExportWorkSheets = True Then
                    DoExport = True
                End If
                If Me.IsHiddenSheet(MySheetName) AndAlso options.ExportHiddenSheets = False Then
                    DoExport = False
                End If

                If DoExport Then
                    ExportSheetNames.Add(MySheetName)
                End If
            Next
            Return ExportSheetNames
        End Function

        Private Function GetHtmlActiveSheet(exportSheetNames As List(Of String)) As String
            Dim ActiveSheetName = Me.SelectedSheetName
            If ExportSheetNames.Contains(ActiveSheetName) = False Then
                ActiveSheetName = ExportSheetNames.First
            End If
            Return ActiveSheetName
        End Function

        Private Function CaptureHtmlSheetContent(worksheetName As String, options As HtmlSheetExportOptions,
                                                 output As HtmlExportWriter) As Action(Of HtmlExportWriter)
            Return options.CaptureSheetContent(output,
                Sub(captureOptions, content) AppendHtmlSheetContent(worksheetName, content, captureOptions))
        End Function

        ''' <summary>
        ''' Exports a worksheet to a complete HTML file.
        ''' </summary>
        ''' <param name="worksheetName">Name of the worksheet.</param>
        ''' <param name="fileName">Path of the target HTML file.</param>
        ''' <param name="options">Options controlling the operation.</param>
        ''' <remarks>Writes UTF-8 with a byte order mark and replaces an existing file. Includes document markup, a worksheet section, and the configured title.</remarks>
        ''' <exception cref="NotSupportedException">The engine does not support ExcelOps HTML export.</exception>
        Public Sub ExportSheetToHtml(worksheetName As String, fileName As String, options As HtmlSheetExportOptions)
            ExportSheetToHtml(worksheetName, fileName, options, HtmlDocumentExportParts.FullHtmlDocument)
        End Sub

        ''' <summary>
        ''' Exports the selected worksheet HTML parts to a file.
        ''' </summary>
        ''' <param name="worksheetName">Name of the worksheet.</param>
        ''' <param name="fileName">Path of the target HTML file.</param>
        ''' <param name="options">Non-null options controlling the generated markup and range.</param>
        ''' <param name="exportedHtmlDocumentParts">Document, section, or table-only output.</param>
        ''' <remarks>Writes UTF-8 with a byte order mark. Rendering failures occur before opening the target file.</remarks>
        ''' <exception cref="ArgumentNullException"><paramref name="options"/> is null.</exception>
        ''' <exception cref="ArgumentOutOfRangeException">An export mode or range bound is invalid.</exception>
        ''' <exception cref="ArgumentException">The range partially intersects merged cells or header settings conflict.</exception>
        ''' <exception cref="NotSupportedException">The engine does not support ExcelOps HTML export.</exception>
        Public Sub ExportSheetToHtml(worksheetName As String, fileName As String, options As HtmlSheetExportOptions, exportedHtmlDocumentParts As HtmlDocumentExportParts)
            Dim media As New HtmlExportMedia(options, isFileExport:=True)
            Dim html = BuildHtmlSheet(worksheetName, options, exportedHtmlDocumentParts, media)
            media.WriteFileAsync(fileName, html, useAsync:=False).GetAwaiter().GetResult()
        End Sub

#If Not NETFRAMEWORK Then
        ''' <summary>
        ''' Exports worksheet content to a file using asynchronous file writing.
        ''' </summary>
        ''' <param name="worksheetName">Name of the worksheet.</param>
        ''' <param name="fileName">Path of the target HTML file.</param>
        ''' <param name="options">Options controlling the operation.</param>
        ''' <remarks>
        ''' Retains engine content without document markup, a worksheet section, or title.
        ''' Generates content synchronously, then writes UTF-8 with a byte order mark and replaces an existing file.
        ''' This legacy Async Sub does not return an awaitable task. Exceptions follow Async Sub synchronization-context behavior.
        ''' </remarks>
        <Obsolete("Use ExportSheetToHtmlFileAsync instead; it returns an awaitable Task. Select HtmlDocumentExportParts.TableOnly to retain legacy output.", False)>
        <System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)>
        Public Async Sub ExportSheetToHtmlAsync(worksheetName As String, fileName As String, options As HtmlSheetExportOptions)
            Await ExportSheetToHtmlFileAsync(worksheetName, fileName, options, HtmlDocumentExportParts.TableOnly)
        End Sub
#End If

        ''' <summary>
        ''' Exports worksheet HTML to a file with awaitable asynchronous writing.
        ''' </summary>
        ''' <param name="worksheetName">Name of the worksheet.</param>
        ''' <param name="fileName">Path of the target HTML file.</param>
        ''' <param name="options">Non-null options controlling the generated markup and range.</param>
        ''' <param name="exportedHtmlDocumentParts">Document, section, or table-only output. The default is a complete document.</param>
        ''' <returns>A task that completes after the UTF-8 file has been written and closed.</returns>
        ''' <remarks>
        ''' Generates HTML synchronously, then writes UTF-8 with a byte order mark.
        ''' Output matches the synchronous export for the same mode. Rendering failures do not replace the target file.
        ''' </remarks>
        ''' <exception cref="ArgumentNullException"><paramref name="options"/> is null.</exception>
        ''' <exception cref="ArgumentOutOfRangeException">An export mode or range bound is invalid.</exception>
        ''' <exception cref="ArgumentException">The range partially intersects merged cells or header settings conflict.</exception>
        ''' <exception cref="NotSupportedException">The engine does not support ExcelOps HTML export.</exception>
        Public Async Function ExportSheetToHtmlFileAsync(worksheetName As String, fileName As String, options As HtmlSheetExportOptions, Optional exportedHtmlDocumentParts As HtmlDocumentExportParts = HtmlDocumentExportParts.FullHtmlDocument) As Task
            Dim media As New HtmlExportMedia(options, isFileExport:=True)
            Dim html = BuildHtmlSheet(worksheetName, options, exportedHtmlDocumentParts, media)
            Await media.WriteFileAsync(fileName, html, useAsync:=True).ConfigureAwait(False)
        End Function

        ''' <summary>
        ''' Generates a complete HTML document for a worksheet.
        ''' </summary>
        ''' <param name="worksheetName">Name of the worksheet.</param>
        ''' <param name="options">Options controlling the operation.</param>
        ''' <returns>A new string builder containing document markup, a worksheet section, and the configured title.</returns>
        ''' <remarks>Rendering support depends on the engine; EPPlus exports cell tables, not images or charts.</remarks>
        ''' <exception cref="NotSupportedException">The engine does not support ExcelOps HTML export.</exception>
        Public Function ExportSheetToHtml(worksheetName As String, options As HtmlSheetExportOptions) As System.Text.StringBuilder
            Return ExportSheetToHtml(worksheetName, options, HtmlDocumentExportParts.FullHtmlDocument)
        End Function

        ''' <summary>
        ''' Generates the selected worksheet HTML parts.
        ''' </summary>
        ''' <param name="worksheetName">Name of the worksheet.</param>
        ''' <param name="options">Non-null options controlling the generated markup and range.</param>
        ''' <param name="exportedHtmlDocumentParts">Document, section, or table-only output.</param>
        ''' <returns>A new string builder containing the selected HTML parts.</returns>
        ''' <exception cref="ArgumentNullException"><paramref name="options"/> is null.</exception>
        ''' <exception cref="ArgumentOutOfRangeException">An export mode or range bound is invalid.</exception>
        ''' <exception cref="ArgumentException">The range partially intersects merged cells or header settings conflict.</exception>
        ''' <exception cref="NotSupportedException">The engine does not support ExcelOps HTML export.</exception>
        Public Function ExportSheetToHtml(worksheetName As String, options As HtmlSheetExportOptions, exportedHtmlDocumentParts As HtmlDocumentExportParts) As System.Text.StringBuilder
            Dim media As New HtmlExportMedia(options, isFileExport:=False)
            Dim html = BuildHtmlSheet(worksheetName, options, exportedHtmlDocumentParts, media)
            media.PublishAssets()
            Return html
        End Function

        Private Function BuildHtmlSheet(worksheetName As String, options As HtmlSheetExportOptions,
                                        exportedHtmlDocumentParts As HtmlDocumentExportParts, media As HtmlExportMedia) As StringBuilder
            Dim sb As New StringBuilder()
            Dim output = CreateHtmlExportWriter(sb, options)
            output.Media = media
            AppendHtmlSheet(worksheetName, HtmlWorkbookExportOptions.Slugify(worksheetName), True, output, options, exportedHtmlDocumentParts)
            Return sb
        End Function

        ''' <summary>
        ''' Appends worksheet HTML to a string builder.
        ''' </summary>
        ''' <param name="worksheetName">Name of the worksheet.</param>
        ''' <param name="sb">Non-null string builder receiving the generated HTML. Existing content is retained.</param>
        ''' <param name="anchorName">Nonblank section ID and legacy HTML anchor name. Ignored for table-only output.</param>
        ''' <param name="initiallyVisible">Whether the worksheet section is initially visible when using sheet-switching styles.</param>
        ''' <param name="options">Non-null options controlling the generated markup.</param>
        ''' <param name="exportedHtmlDocumentParts">Document, section, or table-only output.</param>
        ''' <exception cref="ArgumentOutOfRangeException"><paramref name="exportedHtmlDocumentParts"/> is not a defined export mode.</exception>
        ''' <exception cref="ArgumentNullException"><paramref name="sb"/> or <paramref name="options"/> is null, or a required anchor name is blank.</exception>
        ''' <exception cref="ArgumentException">The range partially intersects merged cells or header settings conflict.</exception>
        ''' <exception cref="NotSupportedException">The engine does not support ExcelOps HTML export.</exception>
        Public Sub ExportSheetToHtml(worksheetName As String, anchorName As String, initiallyVisible As Boolean, sb As System.Text.StringBuilder, options As HtmlSheetExportOptions, exportedHtmlDocumentParts As HtmlDocumentExportParts)
            Dim output = CreateHtmlExportWriter(sb, options)
            output.Media = New HtmlExportMedia(options, isFileExport:=False)
            Dim start = sb.Length
            Try
                AppendHtmlSheet(worksheetName, anchorName, initiallyVisible, output, options, exportedHtmlDocumentParts)
                output.Media.PublishAssets()
            Catch
                sb.Length = start
                Throw
            End Try
        End Sub

        Private Sub AppendHtmlSheet(worksheetName As String, anchorName As String, initiallyVisible As Boolean, output As HtmlExportWriter,
                                    options As HtmlSheetExportOptions, exportedHtmlDocumentParts As HtmlDocumentExportParts,
                                    Optional capturedContent As Action(Of HtmlExportWriter) = Nothing)
            EnsureHtmlExportSupported()
            ValidateHtmlGraphicOptions(options)
            ValidateFormulaCalculationMode(options.FormulaCalculationMode)
            If Not [Enum].IsDefined(GetType(HtmlDocumentExportParts), exportedHtmlDocumentParts) Then
                Throw New ArgumentOutOfRangeException(NameOf(exportedHtmlDocumentParts))
            End If
            If SerializeWorkbookOperations AndAlso capturedContent Is Nothing Then
                Using LockWorkbookOperation()
                    capturedContent = CaptureHtmlSheetContent(worksheetName, options, output)
                End Using
            End If
            If exportedHtmlDocumentParts = HtmlDocumentExportParts.FullHtmlDocument Then
                output.AppendLine(options.EffectiveHtmlDocumentHeaderAndBody)
            End If
            If exportedHtmlDocumentParts <> HtmlDocumentExportParts.TableOnly Then
                output.AppendMarkup(Sub(builder) options.GenerateBeginSheetSection(builder, anchorName, initiallyVisible))
                output.AppendMarkup(Sub(builder) options.GenerateSheetSectionTitle(builder, worksheetName))
            End If
            If capturedContent Is Nothing Then
                AppendHtmlSheetContent(worksheetName, output, options)
            Else
                capturedContent(output)
            End If
            If exportedHtmlDocumentParts <> HtmlDocumentExportParts.TableOnly Then
                output.AppendMarkup(AddressOf options.GenerateEndSheetSection)
            End If
            If exportedHtmlDocumentParts = HtmlDocumentExportParts.FullHtmlDocument Then
                output.AppendLine().AppendLine(options.EffectiveHtmlDocumentEnd)
            End If
        End Sub

        ''' <summary>Gets the default limits of a renderer that supports bounded HTML export.</summary>
        ''' <value>The default limits, or <see langword="Nothing"/> for a legacy renderer.</value>
        Protected Overridable ReadOnly Property DefaultHtmlExportResourceLimits As HtmlExportResourceLimits
            Get
                Return Nothing
            End Get
        End Property

        ''' <summary>Creates the writer used to enforce the engine's HTML export limits.</summary>
        ''' <param name="builder">The destination for generated HTML.</param>
        ''' <param name="options">The HTML export options.</param>
        ''' <returns>A writer with a fresh budget.</returns>
        ''' <exception cref="ArgumentNullException"><paramref name="builder"/> or <paramref name="options"/> is null.</exception>
        ''' <exception cref="NotSupportedException">The engine cannot enforce the requested limits.</exception>
        Protected Function CreateHtmlExportWriter(builder As StringBuilder, options As HtmlSheetExportOptions) As HtmlExportWriter
            If builder Is Nothing Then Throw New ArgumentNullException(NameOf(builder))
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
            EnsureHtmlExportSupported()
            Dim defaultLimits = DefaultHtmlExportResourceLimits
            If defaultLimits IsNot Nothing AndAlso Not UsesBudgetedHtmlRenderer() Then defaultLimits = Nothing
            If options.ResourceLimits IsNot Nothing AndAlso defaultLimits Is Nothing Then
                Throw New NotSupportedException("This engine does not support configurable HTML export resource limits.")
            End If
            Return New HtmlExportWriter(builder, If(options.ResourceLimits, defaultLimits))
        End Function

        Private Function UsesBudgetedHtmlRenderer() As Boolean
            Const flags As BindingFlags = BindingFlags.Instance Or BindingFlags.NonPublic
            Dim engineType = Me.GetType()
            Dim legacyRenderer = engineType.GetMethod(NameOf(ExportSheetToHtmlInternal), flags, Nothing,
                                                      {GetType(String), GetType(StringBuilder), GetType(HtmlSheetExportOptions)}, Nothing)
            Dim boundedRenderer = engineType.GetMethod(NameOf(RenderWorksheetHtml), flags, Nothing,
                                                       {GetType(String), GetType(HtmlExportWriter), GetType(HtmlSheetExportOptions)}, Nothing)
            ' A subclass can still replace a built-in renderer through the earlier override.
            Return boundedRenderer.DeclaringType IsNot GetType(ExcelDataOperationsBase) AndAlso
                legacyRenderer.DeclaringType.IsAssignableFrom(boundedRenderer.DeclaringType)
        End Function

        Private Sub RenderWorksheetHtmlCore(worksheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions)
            If output.HasLimits Then
                RenderWorksheetHtml(worksheetName, output, options)
            Else
                ExportSheetToHtmlInternal(worksheetName, output.Builder, options)
            End If
        End Sub

        ''' <summary>Writes engine-specific worksheet content using the export's shared resource budget.</summary>
        ''' <param name="worksheetName">The worksheet to export.</param>
        ''' <param name="output">The shared writer. Reserve the final worksheet rectangle before rendering it.</param>
        ''' <param name="options">The HTML export options.</param>
        ''' <remarks>Override this method along with <see cref="DefaultHtmlExportResourceLimits"/> to support bounded rendering.</remarks>
        Protected Overridable Sub RenderWorksheetHtml(worksheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions)
            ExportSheetToHtmlInternal(worksheetName, output.Builder, options)
        End Sub

        ''' <summary>
        ''' Defines which parts of an HTML document are emitted for worksheet export.
        ''' </summary>
        Public Enum HtmlDocumentExportParts As Byte
            ''' <summary>
            ''' Includes the document header, styles, body markup, worksheet section, and document ending.
            ''' </summary>
            FullHtmlDocument = 1
            ''' <summary>
            ''' Includes the worksheet section, configured title, and engine content without document header or ending.
            ''' </summary>
            ContentOnly = 2
            ''' <summary>
            ''' Includes only engine worksheet content or its empty placeholder, without document, section, or title markup.
            ''' </summary>
            TableOnly = 3
        End Enum

        ''' <summary>
        ''' Validates the inclusive worksheet bounds used by an HTML exporter.
        ''' </summary>
        ''' <param name="options">Non-null worksheet export options with zero-based bounds.</param>
        ''' <exception cref="ArgumentNullException"><paramref name="options"/> is null.</exception>
        ''' <exception cref="ArgumentOutOfRangeException">A bound is negative, exceeds XLSX limits, or ends before its start.</exception>
        Protected Shared Sub ValidateHtmlExportRange(options As HtmlSheetExportOptions)
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
            If options.FirstRowIndex < 0 OrElse options.FirstRowIndex >= 1048576 Then Throw New ArgumentOutOfRangeException(NameOf(options.FirstRowIndex))
            If options.FirstColumnIndex < 0 OrElse options.FirstColumnIndex >= 16384 Then Throw New ArgumentOutOfRangeException(NameOf(options.FirstColumnIndex))
            If options.LastRowIndex.HasValue AndAlso (options.LastRowIndex.Value < options.FirstRowIndex OrElse options.LastRowIndex.Value >= 1048576) Then Throw New ArgumentOutOfRangeException(NameOf(options.LastRowIndex))
            If options.LastColumnIndex.HasValue AndAlso (options.LastColumnIndex.Value < options.FirstColumnIndex OrElse options.LastColumnIndex.Value >= 16384) Then Throw New ArgumentOutOfRangeException(NameOf(options.LastColumnIndex))
        End Sub

        ''' <summary>
        ''' Gets a value indicating whether the engine supports ExcelOps HTML export.
        ''' </summary>
        ''' <remarks>Defaults to true. An engine that supplies its own renderer must report support here.</remarks>
        Protected Overridable ReadOnly Property SupportsHtmlExport As Boolean
            Get
                Return True
            End Get
        End Property

        Private Sub EnsureHtmlExportSupported()
            If Not SupportsHtmlExport Then Throw New NotSupportedException(EngineName & " does not support ExcelOps HTML export.")
        End Sub

        ''' <summary>
        ''' Appends engine-specific worksheet content without document or section markup.
        ''' </summary>
        ''' <param name="worksheetName">Name of the worksheet.</param>
        ''' <param name="sb">String builder receiving the generated HTML.</param>
        ''' <param name="options">Options controlling the operation.</param>
        ''' <remarks>The caller supplies document markup, section wrappers, and titles. Implementations must retain existing builder content and explicitly reject unsupported exports.</remarks>
        ''' <exception cref="NotSupportedException">The engine does not support ExcelOps HTML export.</exception>
        Protected MustOverride Sub ExportSheetToHtmlInternal(worksheetName As String, sb As System.Text.StringBuilder, options As HtmlSheetExportOptions)

#Region "Colors and Theming (Helpers for e.g. ExcelColorToCssHex() in depending classes)"
        ''' <summary>
        ''' Default-Office-Theme (Office-Standard „Office“).
        ''' </summary>
        ''' <param name="themeIndex">Office theme color index.</param>
        ''' <returns>The resulting color.</returns>
        ''' <remarks>
        ''' 0=Background1, 1=Text1, 2=Background2, 3=Text2,
        ''' 4..9=Accent1..Accent6, 10=Hyperlink, 11=FollowedHyperlink
        ''' </remarks>
        Protected Shared Function DefaultOfficeTheme(themeIndex As Integer) As String
            Select Case themeIndex
                Case 0 : Return "#FFFFFF" ' lt1
                Case 1 : Return "#000000" ' dk1
                Case 2 : Return "#EEECE1" ' lt2
                Case 3 : Return "#1F497D" ' dk2
                Case 4 : Return "#4F81BD" ' Accent1
                Case 5 : Return "#C0504D" ' Accent2
                Case 6 : Return "#9BBB59" ' Accent3
                Case 7 : Return "#8064A2" ' Accent4
                Case 8 : Return "#4BACC6" ' Accent5
                Case 9 : Return "#F79646" ' Accent6
                Case 10 : Return "#0000FF" ' Hyperlink
                Case 11 : Return "#800080" ' FollowedHyperlink (ungefähr)
                Case Else
                    Return Nothing
            End Select
        End Function

        ''' <summary>
        ''' Applies Excel-compatible tint or shade to an RGB color.
        ''' </summary>
        ''' <param name="hex">RGB color encoded as a hexadecimal string.</param>
        ''' <param name="tint">Tint from -1 (black) to 1 (white). Zero preserves the original color.</param>
        ''' <returns>The resulting color.</returns>
        ''' <remarks>Uses Excel's integer HLS range of 0 to 240 and truncates luminance terms separately.</remarks>
        ''' <exception cref="ArgumentOutOfRangeException">The tint is not a finite value from -1 to 1.</exception>
        Protected Shared Function ApplyTint(hex As String, tint As Double) As String
            If Double.IsNaN(tint) OrElse tint < -1 OrElse tint > 1 Then Throw New ArgumentOutOfRangeException(NameOf(tint))
            If tint = 0 Then Return hex
            ' Truncating only the final sum changes several Excel colors by one RGB level.
            Return TransformLuminance(hex, Function(luminance) If(tint < 0,
                CInt(Math.Floor(luminance * (1 + tint))),
                CInt(Math.Floor(luminance * (1 - tint))) + 240 - CInt(Math.Floor(240 * (1 - tint)))))
        End Function

        Friend Shared Function ApplyLuminance(hex As String, modulation As Double, offset As Double) As String
            If modulation = 1 AndAlso offset = 0 Then Return hex
            Return TransformLuminance(hex, Function(luminance) CInt(Math.Max(0, Math.Min(240, Math.Round(luminance * modulation + 240 * offset)))))
        End Function

        Private Shared Function TransformLuminance(hex As String, transform As Func(Of Integer, Integer)) As String
            Dim r = Convert.ToInt32(hex.Substring(1, 2), 16)
            Dim g = Convert.ToInt32(hex.Substring(3, 2), 16)
            Dim b = Convert.ToInt32(hex.Substring(5, 2), 16)
            Dim maximum = Math.Max(r, Math.Max(g, b))
            Dim minimum = Math.Min(r, Math.Min(g, b))
            Dim sum = maximum + minimum
            Dim span = maximum - minimum
            Dim luminance = (sum * 240 + 255) \ 510
            Dim hue As Integer = 0
            Dim saturation As Integer = 0
            If span <> 0 Then
                saturation = If(luminance <= 120, (span * 240 + sum \ 2) \ sum,
                                (span * 240 + (510 - sum) \ 2) \ (510 - sum))
                Dim redDelta = ((maximum - r) * 40 + span \ 2) \ span
                Dim greenDelta = ((maximum - g) * 40 + span \ 2) \ span
                Dim blueDelta = ((maximum - b) * 40 + span \ 2) \ span
                hue = If(maximum = r, blueDelta - greenDelta,
                         If(maximum = g, 80 + redDelta - blueDelta, 160 + greenDelta - redDelta))
            End If
            luminance = transform(luminance)
            Dim upper = If(luminance <= 120, (luminance * (240 + saturation) + 120) \ 240,
                           luminance + saturation - (luminance * saturation + 120) \ 240)
            Dim lower = 2 * luminance - upper
            ' The general conversion also rounds neutral grays the same way as Excel.
            r = (HlsHueToRgb(lower, upper, hue + 80) * 255 + 120) \ 240
            g = (HlsHueToRgb(lower, upper, hue) * 255 + 120) \ 240
            b = (HlsHueToRgb(lower, upper, hue - 80) * 255 + 120) \ 240
            Return $"#{r:X2}{g:X2}{b:X2}"
        End Function

        Private Shared Function HlsHueToRgb(lower As Integer, upper As Integer, hue As Integer) As Integer
            hue = ((hue Mod 240) + 240) Mod 240
            If hue < 40 Then Return lower + ((upper - lower) * hue + 20) \ 40
            If hue < 120 Then Return upper
            If hue < 160 Then Return lower + ((upper - lower) * (160 - hue) + 20) \ 40
            Return lower
        End Function

        ''' <summary>
        ''' Reads a workbook theme's RGB palette in spreadsheet theme-index order.
        ''' </summary>
        ''' <param name="themeXml">Embedded theme XML, or Nothing if the workbook has no theme.</param>
        ''' <returns>Twelve CSS RGB colors indexed as background/text pairs, accents, and hyperlinks.</returns>
        ''' <remarks>A workbook without a theme uses the legacy Office palette. System colors use their cached lastClr RGB values.</remarks>
        ''' <exception cref="NotSupportedException">A theme slot has no supported RGB or cached system color.</exception>
        Protected Shared Function ReadThemeColorPalette(themeXml As System.Xml.XmlDocument) As String()
            Dim result(11) As String
            If themeXml Is Nothing Then
                For index As Integer = 0 To result.Length - 1
                    result(index) = DefaultOfficeTheme(index)
                Next
                Return result
            End If
            Dim slots = {"lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"}
            Dim namespaces As New System.Xml.XmlNamespaceManager(themeXml.NameTable)
            namespaces.AddNamespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
            For index As Integer = 0 To slots.Length - 1
                Dim color = TryCast(themeXml.SelectSingleNode("/a:theme/a:themeElements/a:clrScheme/a:" & slots(index) & "/*", namespaces), System.Xml.XmlElement)
                Dim rgb As String = Nothing
                If color IsNot Nothing Then
                    If color.LocalName = "srgbClr" Then rgb = color.GetAttribute("val")
                    If color.LocalName = "sysClr" Then rgb = color.GetAttribute("lastClr")
                End If
                Dim rgbValue As Integer
                If rgb Is Nothing OrElse rgb.Length <> 6 OrElse Not Integer.TryParse(rgb, Globalization.NumberStyles.HexNumber, Globalization.CultureInfo.InvariantCulture, rgbValue) Then
                    Throw New NotSupportedException("Workbook theme slot " & slots(index) & " has no supported RGB or cached system color.")
                End If
                result(index) = "#" & rgb.ToUpperInvariant()
            Next
            Return result
        End Function

        ''' <summary>
        ''' Vollständiges Mapping der Excel-Standardpalette (Indexed 0..63).
        ''' </summary>
        ''' <param name="index">Zero-based index.</param>
        ''' <returns>The resulting color.</returns>
        ''' <remarks>
        ''' 64=System Foreground, 65=System Background → kein Hex.
        ''' Quelle: OpenXML "indexedColors" Default-Mapping.
        ''' </remarks>
        Protected Shared Function IndexedColor(index As Integer) As String
            Select Case index
                Case 0 : Return "#000000" ' Black (dup. von 8)
                Case 1 : Return "#FFFFFF" ' White (dup. von 9)
                Case 2 : Return "#FF0000" ' Red   (dup. von 10)
                Case 3 : Return "#00FF00" ' Green (dup. von 11)
                Case 4 : Return "#0000FF" ' Blue  (dup. von 12)
                Case 5 : Return "#FFFF00" ' Yellow (dup. von 13)
                Case 6 : Return "#FF00FF" ' Magenta (dup. von 14)
                Case 7 : Return "#00FFFF" ' Cyan (dup. von 15)

                Case 8 : Return "#000000" ' Black
                Case 9 : Return "#FFFFFF" ' White
                Case 10 : Return "#FF0000" ' Red
                Case 11 : Return "#00FF00" ' Lime
                Case 12 : Return "#0000FF" ' Blue
                Case 13 : Return "#FFFF00" ' Yellow
                Case 14 : Return "#FF00FF" ' Magenta
                Case 15 : Return "#00FFFF" ' Aqua

                Case 16 : Return "#800000" ' Maroon
                Case 17 : Return "#008000" ' Green
                Case 18 : Return "#000080" ' Navy
                Case 19 : Return "#808000" ' Olive
                Case 20 : Return "#800080" ' Purple
                Case 21 : Return "#008080" ' Teal
                Case 22 : Return "#C0C0C0" ' Silver
                Case 23 : Return "#808080" ' Gray

                Case 24 : Return "#9999FF"
                Case 25 : Return "#993366"
                Case 26 : Return "#FFFFCC"
                Case 27 : Return "#CCFFFF"
                Case 28 : Return "#660066"
                Case 29 : Return "#FF8080"
                Case 30 : Return "#0066CC"
                Case 31 : Return "#CCCCFF"

                Case 32 : Return "#000080"
                Case 33 : Return "#FF00FF"
                Case 34 : Return "#FFFF00"
                Case 35 : Return "#00FFFF"
                Case 36 : Return "#800080"
                Case 37 : Return "#800000"
                Case 38 : Return "#008080"
                Case 39 : Return "#0000FF"

                Case 40 : Return "#00CCFF"
                Case 41 : Return "#CCFFFF"
                Case 42 : Return "#CCFFCC"
                Case 43 : Return "#FFFF99"
                Case 44 : Return "#99CCFF"
                Case 45 : Return "#FF99CC"
                Case 46 : Return "#CC99FF"
                Case 47 : Return "#FFCC99"

                Case 48 : Return "#3366FF"
                Case 49 : Return "#33CCCC"
                Case 50 : Return "#99CC00"
                Case 51 : Return "#FFCC00"
                Case 52 : Return "#FF9900"
                Case 53 : Return "#FF6600"
                Case 54 : Return "#666699"
                Case 55 : Return "#969696"

                Case 56 : Return "#003366"
                Case 57 : Return "#339966"
                Case 58 : Return "#003300"
                Case 59 : Return "#333300"
                Case 60 : Return "#993300"
                Case 61 : Return "#993366"
                Case 62 : Return "#333399"
                Case 63 : Return "#333333"

                Case 64 : Return Nothing   ' System Foreground
                Case 65 : Return Nothing   ' System Background
                Case Else
                    Return Nothing
            End Select
        End Function
#End Region

    End Class
End Namespace
