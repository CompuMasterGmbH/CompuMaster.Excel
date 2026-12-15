Option Strict On
Option Explicit On

Imports CompuMaster.Epplus4.FormulaParsing.Excel.Functions.Text
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports NUnit.Framework.Legacy
Imports NUnit.Framework.Interfaces

Namespace ExcelOpsTests.Engines

    <Apartment(Threading.ApartmentState.STA)>
    <NonParallelizable>
    Public MustInherit Class ExcelOpsTestBase(Of T As ExcelOps.ExcelDataOperationsBase)

        <TestCaseSource(GetType(WorkbookFormatCases), NameOf(WorkbookFormatCases.RoundTrips))>
        Public Sub WorkbookFormatsRoundTrip(sourceExtension As String, targetExtension As String, operation As String, hasVba As Boolean)
            WorkbookFormatCases.RoundTrip(Function(path, options) CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
                                          sourceExtension, targetExtension, operation, hasVba)
        End Sub

        Protected Sub VerifyLegacyWorkbookFormat(extension As String)
            WorkbookFormatCases.LegacyFormatRoundTrip(
                Function(path, options) CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options), extension)
        End Sub

        Protected Sub VerifyVbaTemplateFromBytes()
            WorkbookFormatCases.RoundTrip(Function(path, options) CreateInstance(IO.File.ReadAllBytes(path), options),
                                          ".xlsm", ".xltm", "SaveAs", True)
        End Sub

        <Test>
        Public Sub UnknownWorkbookFormatIsRejected()
            WorkbookFormatCases.RejectUnsupportedFormat(
                Function(path, options) CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options))
        End Sub

        <TestCase("Save")>
        <TestCase("SaveAs")>
        <TestCase("SaveCopyAs")>
        <TestCase("Add")>
        Public Sub RemovingLastSheetKeepsWorkbookEditableAndSavesValidXlsx(operation As String)
            If GetType(T) Is GetType(MsExcelDataOperations) Then
                Assert.Ignore("Microsoft Excel's native behavior is covered by a separate test.")
            End If
            VerifyEmptyWorksheetLifecycle(Function(path, options) CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options), operation)
        End Sub

        Friend Shared Sub VerifyEmptyWorksheetLifecycle(open As Func(Of String, ExcelDataOperationsOptions, ExcelDataOperationsBase), operation As String)
            Dim folder = IO.Path.Combine(IO.Path.GetTempPath(), "excel-last-sheet-" & Guid.NewGuid().ToString("N"))
            IO.Directory.CreateDirectory(folder)
            Try
                Dim input = IO.Path.Combine(folder, "input.xlsx")
                Dim output = If(operation = "Save", input, IO.Path.Combine(folder, "result.xlsx"))
                Using package As New CompuMaster.Epplus4.ExcelPackage(New IO.FileInfo(input))
                    package.Workbook.Worksheets.Add("Original").Cells("A1").Value = 23
                    package.Save()
                End Using

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
                    .DisableInitialCalculation = True
                }
                Const keep = ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset
                Dim workbook = open(input, options)
                Dim isCommercialSpire = String.Equals(workbook.EngineName, "Spire.Xls", StringComparison.Ordinal)
                Try
                    workbook.RemoveSheet("Original")
                    Assert.That(workbook.IsClosed, [Is].False)
                    Assert.That(workbook.SheetNames(), [Is].Empty)
                    Assert.That(workbook.WorkSheetNames(), [Is].Empty)
                    Assert.That(workbook.SelectedSheetName(), [Is].Null)
                    If operation = "Add" Then
                        workbook.AddSheet("Replacement")
                        workbook.WriteCellValue("Replacement", 0, 0, 42)
                    End If
                    Select Case operation
                        Case "Save"
                            workbook.Save(keep)
                        Case "SaveCopyAs"
                            workbook.SaveCopyAs(output, keep)
                        Case Else
                            workbook.SaveAs(output, keep)
                    End Select
                Finally
                    workbook.Close()
                End Try

                Using reopened As New OpenXmlExcelDataOperations(output, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Dim expectedName = If(operation = "Add", "Replacement", "Sheet1")
                    Dim names = reopened.SheetNames()
                    ' The commercial Spire SDK can add its evaluation sheet when serializing an unlicensed copy.
                    If isCommercialSpire Then names.Remove("Evaluation Warning")
                    Assert.That(names, [Is].EqualTo({expectedName}))
                    Assert.That(reopened.IsHiddenSheet(expectedName), [Is].False)
                    Dim value = reopened.LookupCellValueAsObject(expectedName, 0, 0, FormulaCalculationMode.UseCachedValueOnly)
                    If operation = "Add" Then
                        Assert.That(value, [Is].EqualTo(42.0))
                    Else
                        Assert.That(value, [Is].Null)
                    End If
                End Using
            Finally
                IO.Directory.Delete(folder, recursive:=True)
            End Try
        End Sub


        Protected MustOverride Function _CreateInstanceUninitialized() As T

#Disable Warning CA1716 ' Bezeichner dürfen nicht mit Schlüsselwörtern übereinstimmen
        Protected MustOverride Function _CreateInstance(file As String, mode As ExcelOps.ExcelDataOperationsBase.OpenMode, options As ExcelOps.ExcelDataOperationsOptions) As T
        Protected MustOverride Function _CreateInstance(data As Byte(), options As ExcelOps.ExcelDataOperationsOptions) As T
        Protected MustOverride Function _CreateInstance(data As System.IO.Stream, options As ExcelOps.ExcelDataOperationsOptions) As T
#Enable Warning CA1716 ' Bezeichner dürfen nicht mit Schlüsselwörtern übereinstimmen

        ''' <summary>
        ''' Create a new excel engine instance (reminder: set System.Threading.Thread.CurrentThread.CurrentCulture as required BEFORE creating the instance to ensure the engine uses the correct culture later on)
        ''' </summary>
        ''' <returns></returns>
        Protected Function CreateInstanceUninitialized() As T
            Try
                Return _CreateInstanceUninitialized()
            Catch ex As Exception
                If ex.GetType() Is GetType(PlatformNotSupportedException) Then
                    Throw
                ElseIf ex.GetType() Is GetType(CompuMaster.ComInterop.ComApplicationNotAvailableException) Then
                    Throw
                Else
                    Dim InnerEx As Exception = ex.InnerException
                    Do While InnerEx IsNot Nothing
                        If InnerEx.GetType() Is GetType(PlatformNotSupportedException) Then
                            Throw InnerEx
                        ElseIf InnerEx.GetType() Is GetType(CompuMaster.ComInterop.ComApplicationNotAvailableException) Then
                            Throw InnerEx
                        Else
                            InnerEx = InnerEx.InnerException
                        End If
                    Loop
                End If
                Throw
            End Try
        End Function

        ''' <summary>
        ''' Create a new excel engine instance (reminder: set System.Threading.Thread.CurrentThread.CurrentCulture as required BEFORE creating the instance to ensure the engine uses the correct culture later on)
        ''' </summary>
        ''' <param name="data"></param>
        ''' <param name="passwordForOpening"></param>
        ''' <param name="disableCalculationEngine"></param>
        ''' <returns></returns>
        Protected Function CreateInstance(data As Byte(), options As ExcelOps.ExcelDataOperationsOptions) As T
            Try
                Return _CreateInstance(data, options)
            Catch ex As Exception
                If ex.GetType() Is GetType(PlatformNotSupportedException) Then
                    Throw
                ElseIf ex.GetType() Is GetType(CompuMaster.ComInterop.ComApplicationNotAvailableException) Then
                    Throw
                Else
                    Dim InnerEx As Exception = ex.InnerException
                    Do While InnerEx IsNot Nothing
                        If InnerEx.GetType() Is GetType(PlatformNotSupportedException) Then
                            Throw InnerEx
                        ElseIf InnerEx.GetType() Is GetType(CompuMaster.ComInterop.ComApplicationNotAvailableException) Then
                            Throw InnerEx
                        Else
                            InnerEx = InnerEx.InnerException
                        End If
                    Loop
                End If
                Throw
            End Try
        End Function

        ''' <summary>
        ''' Create a new excel engine instance (reminder: set System.Threading.Thread.CurrentThread.CurrentCulture as required BEFORE creating the instance to ensure the engine uses the correct culture later on)
        ''' </summary>
        ''' <param name="data"></param>
        ''' <param name="passwordForOpening"></param>
        ''' <param name="disableCalculationEngine"></param>
        ''' <returns></returns>
        Protected Function CreateInstance(data As System.IO.Stream, options As ExcelOps.ExcelDataOperationsOptions) As T
            Try
                Return _CreateInstance(data, options)
            Catch ex As Exception
                If ex.GetType() Is GetType(PlatformNotSupportedException) Then
                    Throw
                ElseIf ex.GetType() Is GetType(CompuMaster.ComInterop.ComApplicationNotAvailableException) Then
                    Throw
                Else
                    Dim InnerEx As Exception = ex.InnerException
                    Do While InnerEx IsNot Nothing
                        If InnerEx.GetType() Is GetType(PlatformNotSupportedException) Then
                            Throw InnerEx
                        ElseIf InnerEx.GetType() Is GetType(CompuMaster.ComInterop.ComApplicationNotAvailableException) Then
                            Throw InnerEx
                        Else
                            InnerEx = InnerEx.InnerException
                        End If
                    Loop
                End If
                Throw
            End Try
        End Function

        ''' <summary>
        ''' Create a new excel engine instance (reminder: set System.Threading.Thread.CurrentThread.CurrentCulture as required BEFORE creating the instance to ensure the engine uses the correct culture later on)
        ''' </summary>
        ''' <param name="file"></param>
        ''' <param name="mode"></param>
        ''' <param name="[readOnly]"></param>
        ''' <param name="passwordForOpening"></param>
        ''' <param name="disableCalculationEngine">True to disable calculation engine, e.g. sometimes required with some excel engines to load excel workbooks with circular reference errors successfully</param>
        ''' <returns></returns>
        Protected Function CreateInstance(file As String, mode As ExcelOps.ExcelDataOperationsBase.OpenMode, options As ExcelOps.ExcelDataOperationsOptions) As T
            Try
                Return _CreateInstance(file, mode, options)
            Catch ex As Exception
                If ex.GetType() Is GetType(PlatformNotSupportedException) Then
                    Throw
                ElseIf ex.GetType() Is GetType(CompuMaster.ComInterop.ComApplicationNotAvailableException) Then
                    Throw
                Else
                    Dim InnerEx As Exception = ex.InnerException
                    Do While InnerEx IsNot Nothing
                        If InnerEx.GetType() Is GetType(PlatformNotSupportedException) Then
                            Throw InnerEx
                        ElseIf InnerEx.GetType() Is GetType(CompuMaster.ComInterop.ComApplicationNotAvailableException) Then
                            Throw InnerEx
                        Else
                            InnerEx = InnerEx.InnerException
                        End If
                    Loop
                End If
                Throw
            End Try
        End Function

        ''' <summary>
        ''' Verifies that the positive public calculation option remains the inverse of the negative load option.
        ''' </summary>
        <Test>
        Public Sub AutoCalculationOnLoadIsInverseOfDisableInitialCalculation()
            Dim Workbook As T = Nothing
            Try
                Workbook = Me.CreateInstance(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions("", False, False, False))
                Dim LoadOptionsProperty = GetType(ExcelDataOperationsBase).GetProperty("LoadOptions", Global.System.Reflection.BindingFlags.Instance Or Global.System.Reflection.BindingFlags.NonPublic)
                Dim LoadOptions = DirectCast(LoadOptionsProperty.GetValue(Workbook), ExcelDataOperationsOptions)

                ClassicAssert.True(Workbook.AutoCalculationOnLoad)
                ClassicAssert.False(LoadOptions.DisableInitialCalculation.Value)

                Workbook.AutoCalculationOnLoad = False

                ClassicAssert.False(Workbook.AutoCalculationOnLoad)
                ClassicAssert.True(LoadOptions.DisableInitialCalculation.Value)
            Finally
                If Workbook IsNot Nothing AndAlso Not Workbook.IsClosed Then Workbook.Close()
            End Try
        End Sub

        <OneTimeSetUp>
        Public Sub CommonOneTimeSetup()
            Try
                ClassicAssert.NotNull(Me.CreateInstance(Nothing, ExcelOps.ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)))
            Catch ex As PlatformNotSupportedException
                ClassicAssert.Ignore("Platform not supported: " & ex.Message)
            Catch ex As CompuMaster.ComInterop.ComApplicationNotAvailableException
                ClassicAssert.Ignore("Platform supports COM, but requested COM application not installed: " & ex.Message)
            Catch ex As System.Runtime.InteropServices.COMException
                ClassicAssert.Ignore("Platform not supported or requested COM application not installed: " & ex.Message)
            End Try
        End Sub

        <SetUp>
        Public Sub CommonSetup()
            Test.Console.ResetConsoleForTestOutput()
        End Sub

        <TearDown>
        Public Sub CommonTearDown()
            'Dispose/Finalize/Release COM objects
            CompuMaster.ComInterop.ComTools.GarbageCollectAndWaitForPendingFinalizers()
            'Show test details on failure (only)
            If TestContext.CurrentContext.Result.Outcome = NUnit.Framework.Interfaces.ResultState.Failure Then
                Dim Log As String = Test.Console.GetConsoleLog
                System.Console.WriteLine(Log)
            End If
        End Sub

        Public MustOverride ReadOnly Property ExpectedEngineName As String

        <Test> Public Sub EngineName()
            ClassicAssert.AreEqual(ExpectedEngineName, Me.CreateInstanceUninitialized().EngineName)
        End Sub

        <Test> Public Sub HasVbaProject()
            Dim VbaTestFile = TestEnvironment.FullPathOfExistingTestFile("test_data", "VbaProject.xlsm")
            ClassicAssert.IsTrue(Me.CreateInstance(VbaTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)).HasVbaProject)

            Dim NonVbaTestFile = TestEnvironment.FullPathOfExistingTestFile("test_data", "ExcelOpsGrund01.xlsx")
            ClassicAssert.IsFalse(Me.CreateInstance(NonVbaTestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)).HasVbaProject)
        End Sub

        <Test> Public Sub SaveXlsxWithVbaProjectMustFail()
            Dim Wb As T

            'VBA test file must fail to save until VBA project has been removed
            Dim VbaTestFile = TestEnvironment.FullPathOfExistingTestFile("test_data", "VbaProject.xlsm")
            Dim VbaTestFileClone = TestEnvironment.FullPathOfDynTestFile(NameOf(SaveXlsxWithVbaProjectMustFail), "VbaProject.xlsm")
            Dim NewXlsxTargetPath As String = TestEnvironment.FullPathOfDynTestFile(NameOf(SaveXlsxWithVbaProjectMustFail), "VbaProject.xlsx")
            System.IO.File.Copy(VbaTestFile, VbaTestFileClone)

            Wb = Me.CreateInstance(VbaTestFileClone, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.True(Wb.HasVbaProject)
            ClassicAssert.Throws(Of NotSupportedException)(Sub() Wb.SaveAs(NewXlsxTargetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour))
            Dim FilePathInEngineBefore As String = Wb.WorkbookFilePath
            Wb.RemoveVbaProject()
            If GetType(T) Is GetType(MsExcelDataOperations) Then
                'MS Excel engine: feature RemoveVbaProject not supported + workaround only partially possible
                ClassicAssert.IsNotEmpty(Wb.WorkbookFilePath)
            Else
                ClassicAssert.AreEqual(FilePathInEngineBefore, Wb.WorkbookFilePath)
            End If
            ClassicAssert.False(Wb.HasVbaProject)
            Wb.SaveAs(NewXlsxTargetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
            Wb.Close()

            Wb = Me.CreateInstance(VbaTestFileClone, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
            ClassicAssert.True(Wb.HasVbaProject)
            Wb.Save()
            ClassicAssert.True(Wb.HasVbaProject, "VBA project hasn't been removed automatically")
            Wb.RemoveVbaProject()
            ClassicAssert.False(Wb.HasVbaProject)
            Wb.Save()
            Wb.Close()

            'But new created file saves with success
            Dim NonVbaTestFile = TestEnvironment.FullPathOfExistingTestFile("test_data", "ExcelOpsGrund01.xlsx")
            Dim NonVbaTestFileClone = TestEnvironment.FullPathOfDynTestFile(NameOf(SaveXlsxWithVbaProjectMustFail), "ExcelOpsGrund01.xlsx")
            NewXlsxTargetPath = TestEnvironment.FullPathOfDynTestFile(NameOf(SaveXlsxWithVbaProjectMustFail), "NonVbaProject.xlsx")
            System.IO.File.Copy(NonVbaTestFile, NonVbaTestFileClone)

            Wb = Me.CreateInstance(NonVbaTestFileClone, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.False(Wb.HasVbaProject)
            Wb.SaveAs(NewXlsxTargetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
            Wb.Close()

            Wb = Me.CreateInstance(NonVbaTestFileClone, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
            ClassicAssert.False(Wb.HasVbaProject)
            Wb.Save()
            Wb.Close()

            'Loading a workbook with VBA project + removing VBA project + saving workbook as XLSM + reloading workbook = must still HasVbaProject = False
            VbaTestFile = TestEnvironment.FullPathOfExistingTestFile("test_data", "VbaProject.xlsm")
            NewXlsxTargetPath = TestEnvironment.FullPathOfDynTestFile(NameOf(SaveXlsxWithVbaProjectMustFail), "VbaProject.xlsm")
            Wb = Me.CreateInstance(VbaTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.True(Wb.HasVbaProject)
            Wb.RemoveVbaProject()
            ClassicAssert.False(Wb.HasVbaProject)
            Wb.SaveAs(NewXlsxTargetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
            Wb.Close()
            Wb = Me.CreateInstance(NewXlsxTargetPath, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.False(Wb.HasVbaProject)

        End Sub

        <Test> Public Sub SaveCopyAsVsSaveAsVsSave(<Values("ExcelOpsGrund01.xlsx", "VbaProject.xlsm")> testFileName As String)
            Dim Wb As T
            'Testfile without password
            Dim TestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", testFileName)
            Wb = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Dim HasVbaProjectBefore As Boolean = Wb.HasVbaProject
            Dim FilePathLocationBefore As String = Wb.FilePath

            Assert.That(Wb.ReadOnly, [Is].True)
            Assert.That(Wb.HasVbaProject, [Is].EqualTo(HasVbaProjectBefore))

            Assert.Throws(Of CompuMaster.Excel.ExcelOps.FileReadOnlyException)(Sub() Wb.Save(ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset))

            Dim NewXlsxTargetPath As String
            NewXlsxTargetPath = TestEnvironment.FullPathOfDynTestFile(Wb, "SaveCopyAs.xlsx")
            If HasVbaProjectBefore Then
                Assert.Throws(Of NotSupportedException)(Sub() Wb.SaveCopyAs(NewXlsxTargetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour))
            Else
                Wb.SaveCopyAs(NewXlsxTargetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
            End If

            Assert.That(Wb.ReadOnly, [Is].EqualTo(True))
            Assert.That(Wb.FilePath, [Is].EqualTo(FilePathLocationBefore))
            Assert.That(Wb.HasVbaProject, [Is].EqualTo(HasVbaProjectBefore))

            Assert.Throws(Of CompuMaster.Excel.ExcelOps.FileReadOnlyException)(Sub() Wb.Save(ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset))

            Assert.That(Wb.ReadOnly, [Is].EqualTo(True))
            Assert.That(Wb.FilePath, [Is].EqualTo(FilePathLocationBefore))
            Assert.That(Wb.HasVbaProject, [Is].EqualTo(HasVbaProjectBefore))

            NewXlsxTargetPath = TestEnvironment.FullPathOfDynTestFile(Wb, "SaveAs.xlsx")
            If HasVbaProjectBefore Then
                Assert.Throws(Of NotSupportedException)(Sub() Wb.SaveAs(NewXlsxTargetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour))
                Assert.That(Wb.ReadOnly, [Is].EqualTo(True))
                Assert.That(Wb.FilePath, [Is].EqualTo(FilePathLocationBefore))
                Assert.That(Wb.HasVbaProject, [Is].EqualTo(HasVbaProjectBefore))
            Else
                Wb.SaveAs(NewXlsxTargetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
                Assert.That(Wb.ReadOnly, [Is].EqualTo(False))
                Assert.That(Wb.FilePath, [Is].Not.EqualTo(FilePathLocationBefore))
                Assert.That(Wb.HasVbaProject, [Is].EqualTo(HasVbaProjectBefore))
            End If

            'Wb.ReloadFromFile() '==> if not reloading with Epplus4, following Save() call would fail with System.ArgumentOutOfRangeException : Index was out of range. Must be non-negative and less than the size of the collection. (Parameter 'index')

            If HasVbaProjectBefore Then
                'Never saved as, so still read-only
                Assert.Throws(Of CompuMaster.Excel.ExcelOps.FileReadOnlyException)(Sub() Wb.Save(ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset))
                Assert.That(Wb.ReadOnly, [Is].EqualTo(True))
                Assert.That(Wb.FilePath, [Is].EqualTo(FilePathLocationBefore))
                Assert.That(Wb.HasVbaProject, [Is].EqualTo(HasVbaProjectBefore))
            Else
                Wb.Save(ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                Assert.That(Wb.ReadOnly, [Is].EqualTo(False))
                Assert.That(Wb.FilePath, [Is].Not.EqualTo(FilePathLocationBefore))
                Assert.That(Wb.HasVbaProject, [Is].EqualTo(HasVbaProjectBefore))
            End If

            'Save a 2nd time
            If HasVbaProjectBefore Then
                'Never saved as, so still read-only
                Assert.Throws(Of CompuMaster.Excel.ExcelOps.FileReadOnlyException)(Sub() Wb.Save(ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour))
                Assert.That(Wb.ReadOnly, [Is].EqualTo(True))
                Assert.That(Wb.FilePath, [Is].EqualTo(FilePathLocationBefore))
                Assert.That(Wb.HasVbaProject, [Is].EqualTo(HasVbaProjectBefore))
            Else
                Wb.Save(ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
                Assert.That(Wb.ReadOnly, [Is].EqualTo(False))
                Assert.That(Wb.FilePath, [Is].Not.EqualTo(FilePathLocationBefore))
                Assert.That(Wb.HasVbaProject, [Is].EqualTo(HasVbaProjectBefore))
            End If
        End Sub

        <Test> Public Sub LoadFileFromByteArray()
            Dim Wb As T
            'Testfile without password
            Dim TestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "ExcelOpsGrund01.xlsx")
            Dim Data As Byte() = System.IO.File.ReadAllBytes(TestFile)
            If GetType(T) Is GetType(MsExcelDataOperations) Then
                'known to fail because no support for reading files from in-memory
                ClassicAssert.Throws(Of NotSupportedException)(Sub()
                                                                   Me.CreateInstance(Data, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                                                               End Sub)
            Else
                Wb = Me.CreateInstance(Data, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                ClassicAssert.AreEqual("Grunddaten", Wb.SheetNames(0))
                ClassicAssert.That(Wb.ReadOnly, [Is].True)
            End If
        End Sub

        <Test> Public Sub LoadFileFromStream()
            Dim Wb As T
            'Testfile without password
            Dim TestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "ExcelOpsGrund01.xlsx")
            Dim Data As System.IO.Stream = New System.IO.FileStream(TestFile, System.IO.FileMode.Open)
            If GetType(T) Is GetType(MsExcelDataOperations) Then
                'known to fail because no support for reading files from in-memory
                ClassicAssert.Throws(Of NotSupportedException)(Sub()
                                                                   Me.CreateInstance(Data, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                                                               End Sub)
            Else
                Wb = Me.CreateInstance(Data, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                ClassicAssert.AreEqual("Grunddaten", Wb.SheetNames(0))
                ClassicAssert.That(Wb.ReadOnly, [Is].True)
            End If
        End Sub

        <Test> Public Sub PasswordForOpening()
            Dim Wb As T
            'Testfile without password.
            Dim TestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "WorkbookNoPassword.xlsx")
            Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.Greater(Wb.SheetNames.Count, 0)
            Wb.Close()

            Dim PasswordProtectedTestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "WorkbookPasswordProtected.xlsx")

            'Try to reload it without password -> it must fail.
            ClassicAssert.Catch(Of FilePasswordProtectedMismatchException)(Sub() Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "something else")))
            ClassicAssert.Catch(Of FilePasswordProtectedMismatchException)(Sub() Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "")))
            ClassicAssert.Catch(Of FilePasswordProtectedMismatchException)(Sub() Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, Nothing)))
            Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "test"))
            ClassicAssert.Greater(Wb.SheetNames.Count, 0)
            Wb.Close()

        End Sub

        <Test> Public Sub PasswordForOpeningXls()
            Dim Wb As T
            Dim PasswordProtectedTestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "WorkbookPasswordProtected.xls")

            Select Case Me.CreateInstanceUninitialized().EngineName
                Case "Epplus 4 (LGPL)", "Epplus (Polyform license edition)"
                    ClassicAssert.Throws(Of BinaryXlsFileNotSupportedException)(Sub() Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "something else")))
                    ClassicAssert.Throws(Of BinaryXlsFileNotSupportedException)(Sub() Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "")))
                    ClassicAssert.Throws(Of BinaryXlsFileNotSupportedException)(Sub() Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, Nothing)))
                    ClassicAssert.Throws(Of BinaryXlsFileNotSupportedException)(Sub() Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "test")))
                Case Else
                    ClassicAssert.Catch(Of FilePasswordProtectedMismatchException)(Sub() Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "something else")))
                    ClassicAssert.Catch(Of FilePasswordProtectedMismatchException)(Sub() Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "")))
                    ClassicAssert.Catch(Of FilePasswordProtectedMismatchException)(Sub() Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, Nothing)))
                    Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "test"))
                    ClassicAssert.Greater(Wb.SheetNames.Count, 0)
                    Wb.Close()
            End Select

        End Sub

        <Test> Public Sub PasswordForOpeningXlsb()
            Dim Wb As T
            'Testfile without password.
            Dim TestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "WorkbookNoPassword.xlsb")

            Select Case Me.CreateInstanceUninitialized().EngineName
                Case "Epplus 4 (LGPL)", "Epplus (Polyform license edition)"
                    ClassicAssert.Throws(Of BinaryXlsbFileNotSupportedException)(Sub() Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)))
                Case Else
                    Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                    ClassicAssert.Greater(Wb.SheetNames.Count, 0)
                    Wb.Close()
            End Select

            Dim PasswordProtectedTestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "WorkbookPasswordProtected.xlsb")

            'Try to reload it without password -> it must fail.
            ClassicAssert.Catch(Of FilePasswordProtectedMismatchException)(Sub() Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "something else")))
            ClassicAssert.Catch(Of FilePasswordProtectedMismatchException)(Sub() Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "")))
            ClassicAssert.Catch(Of FilePasswordProtectedMismatchException)(Sub() Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, Nothing)))
            Select Case Me.CreateInstanceUninitialized().EngineName
                Case "Epplus 4 (LGPL)", "Epplus (Polyform license edition)"
                    ClassicAssert.Throws(Of BinaryXlsbFileNotSupportedException)(Sub() Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "test")))
                Case Else
                    Wb = Me.CreateInstance(PasswordProtectedTestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly, "test"))
                    ClassicAssert.Greater(Wb.SheetNames.Count, 0)
                    Wb.Close()
            End Select

        End Sub

        <Test> Public Sub BinaryXlsFileNotSupported()
            Dim Wb As T
            Dim TestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "WorkbookNoPassword.xls")

            Select Case Me.CreateInstanceUninitialized().EngineName
                Case "Epplus 4 (LGPL)", "Epplus (Polyform license edition)"
                    ClassicAssert.Throws(Of BinaryXlsFileNotSupportedException)(Sub() Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)))
                Case Else
                    Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                    ClassicAssert.Greater(Wb.SheetNames.Count, 0)
            End Select
        End Sub

        <Test> Public Sub CreateWorkbookWithoutFilePath()
            Dim Wb As T
            Dim TestFile As String

            TestFile = Nothing
            Wb = Me.CreateInstanceUninitialized()
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(TestFile, Wb.WorkbookFilePath)
            Wb.Close()

            TestFile = Nothing
            Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(TestFile, Wb.WorkbookFilePath)
            Wb.Close()

            TestFile = ""
            Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
            ClassicAssert.AreEqual(Nothing, Wb.FilePath)
            ClassicAssert.AreEqual(Nothing, Wb.WorkbookFilePath)
            Wb.Close()
        End Sub

        <Test> Public Sub CreateAndSaveAsAndFilePath()
            Dim Wb As T
            Dim TestFile As String = TestEnvironment.FullPathOfDynTestFile(Me.CreateInstanceUninitialized, "created-workbook.xlsx")
            Dim TestFile2 As String = TestEnvironment.FullPathOfDynTestFile(Me.CreateInstanceUninitialized, "created-workbook2.xlsx")

            'Creating a new workbook without pre-defined file name must fail on Save(), but successful on SaveAs()
            Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.AreEqual(True, Wb.ReadOnly, "Newly created files must be ReadOnly if file path hasn't been set up, but ReadWrite if file path has been set up")
            Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
            ClassicAssert.AreEqual(False, Wb.ReadOnly, "Newly created files must be ReadOnly if file path hasn't been set up, but ReadWrite if file path has been set up")
            Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile))
            ClassicAssert.AreEqual(TestFile = Nothing, Wb.ReadOnly, "Newly created files must be ReadOnly if file path hasn't been set up, but ReadWrite if file path has been set up")
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(Nothing, Wb.WorkbookFilePath)
            Wb.Save()
            Wb.ReadOnly = True
            ClassicAssert.Throws(Of FileReadOnlyException)(Sub() Wb.Save())
            ClassicAssert.Throws(Of FileReadOnlyException)(Sub() Wb.SaveAs(TestFile, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour))
            Wb.SaveAs(TestFile2, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
            Wb.Close()

            'Creating a new workbook must fail with a pre-defined file name if there is already a file
            ClassicAssert.Throws(Of FileAlreadyExistsException)(Sub()
                                                                    Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
                                                                End Sub)
            System.IO.File.Delete(TestFile) 'Delete the file for next test block

            'Creating a new workbook must always be ReadOnly and saving it without a name must be forbidden
            Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
            ClassicAssert.AreEqual(TestFile = Nothing, Wb.ReadOnly, "Newly created files must always be ReadOnly")
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(Nothing, Wb.WorkbookFilePath)
            Wb.Save()
            Wb.SaveAs(TestFile, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
            ClassicAssert.AreEqual(False, Wb.ReadOnly, "Newly saved files must always be ReadWrite")
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(TestFile, Wb.WorkbookFilePath)
            Wb.Close()
            ClassicAssert.AreEqual(False, Wb.ReadOnly)
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(Nothing, Wb.WorkbookFilePath)
            Wb.ReloadFromFile()
            ClassicAssert.AreEqual(False, Wb.ReadOnly)
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(TestFile, Wb.WorkbookFilePath)

            'Saving a ReadWrite file must be forbidden
            Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.AreEqual(True, Wb.ReadOnly)
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(TestFile, Wb.WorkbookFilePath)
            ClassicAssert.Throws(Of FileReadOnlyException)(Sub() Wb.Save())
            ClassicAssert.AreEqual(True, Wb.ReadOnly)
            ClassicAssert.Throws(Of FileReadOnlyException)(Sub() Wb.SaveAs(TestFile, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour))
            ClassicAssert.AreEqual(True, Wb.ReadOnly)
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(TestFile, Wb.WorkbookFilePath)
            Wb.Close()

            'Saving a ReadWrite file must be allowed
            Wb = Me.CreateInstance(TestFile, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite))
            ClassicAssert.AreEqual(False, Wb.ReadOnly)
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(TestFile, Wb.WorkbookFilePath)
            Wb.Save()
            ClassicAssert.AreEqual(False, Wb.ReadOnly)
            Wb.SaveAs(TestFile, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
            ClassicAssert.AreEqual(False, Wb.ReadOnly)
            ClassicAssert.AreEqual(TestFile, Wb.FilePath)
            ClassicAssert.AreEqual(TestFile, Wb.WorkbookFilePath)
            Wb.Close()
        End Sub

        <Test>
        Public Sub CreateInstanceWithOrWithoutCreationOfWorkbook()
            Dim workbook As ExcelDataOperationsBase

            workbook = Me.CreateInstanceUninitialized()
            Select Case workbook.GetType
                Case GetType(MsExcelDataOperations)
                    'Accept fact that a new workbook is opened automatically
                    'Assert.NotZero(workbook.SheetNames.Count)
                    ClassicAssert.Throws(Of System.NullReferenceException)(Function() workbook.SheetNames.Count)
                Case Else
                    'No workbook opened - must be done in 2ndary step
                    ClassicAssert.Throws(Of InvalidOperationException)(Function() workbook.SheetNames.Count)
            End Select
            workbook.Close()

            workbook = Me.CreateInstance(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.AreEqual(1, workbook.SheetNames.Count, "Sheets Count")
            ClassicAssert.AreEqual("Sheet1", workbook.SheetNames(0))
            workbook.Close()

        End Sub

        <Test> Public Overridable Sub CopySheetContent()
            Dim eppeoIn As ExcelOps.ExcelDataOperationsBase = Nothing
            Dim eppeoOut As ExcelOps.ExcelDataOperationsBase = Nothing
            Dim TestControllingToolFileNameIn As String
            Dim TestControllingToolFileNameOutTemplate As String
            Dim TestControllingToolFileNameOut As String

            TestControllingToolFileNameIn = TestFiles.TestFileGrund01.FullName
            TestControllingToolFileNameOutTemplate = TestFiles.TestFileGrund02.FullName
            TestControllingToolFileNameOut = TestEnvironment.FullPathOfDynTestFile(Me.CreateInstanceUninitialized, "CopySheetContent_" & GetType(T).Name & ".xlsx")
            Try
                Console.WriteLine("Test file in: " & TestControllingToolFileNameIn)
                Console.WriteLine("Test file output template: " & TestControllingToolFileNameOutTemplate)
                Console.WriteLine("Test file output: " & TestControllingToolFileNameOut)

                eppeoIn = Me.CreateInstance(TestControllingToolFileNameIn, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                eppeoOut = Me.CreateInstance(TestControllingToolFileNameOutTemplate, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

                Const SheetToCopy As String = "Grunddaten"
                eppeoIn.CopySheetContent(SheetToCopy, eppeoOut, ExcelOps.ExcelDataOperationsBase.CopySheetOption.TargetSheetMightExist)
                eppeoOut.SelectSheet(SheetToCopy)
                eppeoOut.SaveAs(TestControllingToolFileNameOut, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                ClassicAssert.AreEqual(eppeoIn.SheetContentMatrix(SheetToCopy, ExcelDataOperationsBase.MatrixContent.FormulaOrFormattedText), eppeoOut.SheetContentMatrix(SheetToCopy, ExcelDataOperationsBase.MatrixContent.FormulaOrFormattedText))
                ClassicAssert.Pass("Required manual, optical review for comparison to check for formattings")
            Finally
                If eppeoIn IsNot Nothing Then eppeoIn.Close()
                If eppeoOut IsNot Nothing Then eppeoOut.Close()
            End Try
        End Sub

        <Test> Public Sub ExcelOpsTestCollection_ZahlenUndProzentwerte()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestFiles.TestFileExcelOpsTestCollection.FullName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Dim SheetName As String
            SheetName = "ZahlenUndProzentwerte"
            ClassicAssert.AreEqual("0.00", eppeo.LookupCellFormat(SheetName, 0, 1))
            ClassicAssert.AreEqual("0.00%", eppeo.LookupCellFormat(SheetName, 1, 1))
            ClassicAssert.AreEqual(10.0, System.Math.Round(eppeo.LookupCellValue(Of Double)(SheetName, 0, 1, FormulaCalculationMode.EngineDefault), 2))
            ClassicAssert.AreEqual(0.1, System.Math.Round(eppeo.LookupCellValue(Of Double)(SheetName, 1, 1, FormulaCalculationMode.EngineDefault), 2))
            eppeo.WriteCellValue(Of Double)(SheetName, 0, 1, 20.0)
            eppeo.WriteCellValue(Of Double)(SheetName, 1, 1, 0.2)
            ClassicAssert.AreEqual(20.0, System.Math.Round(eppeo.LookupCellValue(Of Double)(SheetName, 0, 1, FormulaCalculationMode.EngineDefault), 2))
            ClassicAssert.AreEqual(0.2, System.Math.Round(eppeo.LookupCellValue(Of Double)(SheetName, 1, 1, FormulaCalculationMode.EngineDefault), 2))
        End Sub

        <Test> Public Sub IsMergedCell()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestControllingToolFileName As String = TestFiles.TestFileMergedCells.FullName
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Const SheetName As String = "MergedCellsTest"
            ClassicAssert.True(eppeo.IsMergedCell(SheetName, 0, 0))
            ClassicAssert.True(eppeo.IsMergedCell(SheetName, 1, 0))
            ClassicAssert.True(eppeo.IsMergedCell(SheetName, 0, 1))
            ClassicAssert.True(eppeo.IsMergedCell(SheetName, 2, 0))
            ClassicAssert.True(eppeo.IsMergedCell(SheetName, 0, 2))
            ClassicAssert.True(eppeo.IsMergedCell(SheetName, 2, 2))
            ClassicAssert.False(eppeo.IsMergedCell(SheetName, 3, 0))
            ClassicAssert.False(eppeo.IsMergedCell(SheetName, 0, 3))
        End Sub

        <Test> Public Sub MergeAndUnMergedCell()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestControllingToolFileName As String = TestFiles.TestFileMergedCells.FullName
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Const SheetName As String = "MergedCellsTest"
            ClassicAssert.True(eppeo.IsMergedCell(SheetName, 0, 0))
            ClassicAssert.True(eppeo.IsMergedCell(SheetName, 2, 2))
            eppeo.UnMergeCells(SheetName, 1, 1)
            ClassicAssert.False(eppeo.IsMergedCell(SheetName, 0, 0))
            ClassicAssert.False(eppeo.IsMergedCell(SheetName, 2, 2))
            eppeo.MergeCells(SheetName, 0, 0, 2, 2)
            ClassicAssert.True(eppeo.IsMergedCell(SheetName, 0, 0))
            ClassicAssert.True(eppeo.IsMergedCell(SheetName, 2, 2))
        End Sub

        <Test> Public Sub MergedCells()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestControllingToolFileName As String = TestFiles.TestFileMergedCells.FullName
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Dim SheetName As String = "MergedCellsTest"
            ClassicAssert.AreEqual("A1:C3", String.Join(";"c, eppeo.MergedCells(SheetName).Select(Of String)(Function(x) x.LocalAddress)))

            TestControllingToolFileName = TestFiles.TestFileGrund01.FullName
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            SheetName = "Grunddaten"
            ClassicAssert.AreEqual("", String.Join(";"c, eppeo.MergedCells(SheetName).Select(Of String)(Function(x) x.LocalAddress)))
        End Sub

        <Test> Public Sub AutoFitColumns()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestControllingToolFileName As String = TestFiles.TestFileMergedCells.FullName
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Const SheetName As String = "MergedCellsTest"
            Try
                ClassicAssert.AreEqual(2, eppeo.LookupLastCell(SheetName).ColumnIndex)
                eppeo.AutoFitColumns(SheetName, 0, 250.0)
                eppeo.AutoFitColumns(SheetName, 0)
                eppeo.AutoFitColumns(SheetName, 80.0)
                eppeo.AutoFitColumns(SheetName)
            Catch ex As PlatformNotSupportedException
                'System.Drawing.Common is not supported on platform
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As System.TypeInitializationException
                'The type initializer for 'Gdip' threw an exception.
                '---> System.PlatformNotSupportedException System.Drawing.Common Is Not supported on non-Windows platforms. See https://aka.ms/systemdrawingnonwindows for more information.
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            End Try
        End Sub

        <Test> Public Sub SheetNames()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim EppeoSheetNamesList As List(Of String)

            Dim TestFileName As String
            TestFileName = TestFiles.TestFileGrund01.FullName
            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            EppeoSheetNamesList = eppeo.SheetNames
            System.Console.WriteLine("## " & System.IO.Path.GetFileName(TestFileName))
            System.Console.WriteLine(Strings.Join(EppeoSheetNamesList.ToArray, ","))
            ClassicAssert.AreEqual("Grunddaten,Kostenplanung", Strings.Join(EppeoSheetNamesList.ToArray, ","))

            TestFileName = TestFiles.TestFileChartSheet01.FullName
            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            EppeoSheetNamesList = eppeo.SheetNames
            System.Console.WriteLine()
            System.Console.WriteLine("## " & System.IO.Path.GetFileName(TestFileName))
            System.Console.WriteLine(Strings.Join(EppeoSheetNamesList.ToArray, ","))
            ClassicAssert.AreEqual("data,chart", Strings.Join(EppeoSheetNamesList.ToArray, ","))
        End Sub

        <Test> Public Sub SheetIndex()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestFileName As String
            TestFileName = TestFiles.TestFileChartSheet01.FullName
            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.AreEqual(0, eppeo.SheetIndex("data"))
            ClassicAssert.AreEqual(1, eppeo.SheetIndex("chart"))
            ClassicAssert.AreEqual(-1, eppeo.SheetIndex("doesntexist"))
        End Sub

        <Test> Public Sub WorkSheetNames()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim EppeoSheetNamesList As List(Of String)

            Dim TestFileName As String
            TestFileName = TestFiles.TestFileChartSheet01.FullName
            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            EppeoSheetNamesList = eppeo.WorkSheetNames
            System.Console.WriteLine("## " & System.IO.Path.GetFileName(TestFileName))
            System.Console.WriteLine(Strings.Join(EppeoSheetNamesList.ToArray, ","))
            ClassicAssert.AreEqual("data", Strings.Join(EppeoSheetNamesList.ToArray, ","))
        End Sub

        <Test> Public Sub WorkSheetIndex()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestFileName As String
            TestFileName = TestFiles.TestFileChartSheet01.FullName
            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.AreEqual(0, eppeo.WorkSheetIndex("data"))
            ClassicAssert.AreEqual(-1, eppeo.WorkSheetIndex("chart"))
        End Sub

        <Test> Public Sub SelectedSheetName()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase

            Dim TestFileName As String
            TestFileName = TestFiles.TestFileGrund03.FullName
            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

            ClassicAssert.That(eppeo.SelectedSheetName, [Is].EqualTo("Ausgewählt"))

            If eppeo.EngineName = "Spire.Xls" Then
                'known to insert sheet "Evaluation Warning" --> do not test
                ClassicAssert.Ignore("Testing must fail because of added sheet ""Evaluation Warning""")
            End If

            eppeo.SelectSheet(0)
            eppeo.SaveAs(TestEnvironment.FullPathOfDynTestFile(eppeo, "SelectedSheet.Grunddaten.0.xlsx"), ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
            System.Console.WriteLine("OUT: " & eppeo.FilePath)
            ClassicAssert.That(eppeo.SelectedSheetName, [Is].EqualTo("Grunddaten"))

            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            eppeo.SelectSheet(1)
            eppeo.SaveAs(TestEnvironment.FullPathOfDynTestFile(eppeo, "SelectedSheet.Ausgewählt.1.xlsx"), ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
            System.Console.WriteLine("OUT: " & eppeo.FilePath)
            ClassicAssert.That(eppeo.SelectedSheetName, [Is].EqualTo("Ausgewählt"))

            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            eppeo.SelectSheet(2)
            eppeo.SaveAs(TestEnvironment.FullPathOfDynTestFile(eppeo, "SelectedSheet.Kostenplanung.2.xlsx"), ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
            System.Console.WriteLine("OUT: " & eppeo.FilePath)
            ClassicAssert.That(eppeo.SelectedSheetName, [Is].EqualTo("Kostenplanung"))

            eppeo.SelectSheet("Grunddaten")
            eppeo.SaveAs(TestEnvironment.FullPathOfDynTestFile(eppeo, "SelectedSheet.Grunddaten.xlsx"), ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
            System.Console.WriteLine("OUT: " & eppeo.FilePath)
            ClassicAssert.That(eppeo.SelectedSheetName, [Is].EqualTo("Grunddaten"))

            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            eppeo.SelectSheet("Kostenplanung")
            eppeo.SaveAs(TestEnvironment.FullPathOfDynTestFile(eppeo, "SelectedSheet.Kostenplanung.xlsx"), ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
            System.Console.WriteLine("OUT: " & eppeo.FilePath)
            ClassicAssert.That(eppeo.SelectedSheetName, [Is].EqualTo("Kostenplanung"))

        End Sub

        <Test> Public Sub SelectedSheetName2()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase

            Dim TestFileName As String
            TestFileName = TestFiles.TestFileHtmlExport01.FullName
            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

            ClassicAssert.That(eppeo.SelectedSheetName, [Is].EqualTo("Onboarding offen"))
            eppeo.SelectSheet("Upload erledigt")
            ClassicAssert.That(eppeo.SelectedSheetName, [Is].EqualTo("Upload erledigt"))
        End Sub

        <Test> Public Sub ChartSheetNames()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim EppeoSheetNamesList As List(Of String)

            Dim TestFileName As String
            TestFileName = TestFiles.TestFileChartSheet01.FullName
            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            EppeoSheetNamesList = eppeo.ChartSheetNames
            System.Console.WriteLine("## " & System.IO.Path.GetFileName(TestFileName))
            System.Console.WriteLine(Strings.Join(EppeoSheetNamesList.ToArray, ","))
            ClassicAssert.AreEqual("chart", Strings.Join(EppeoSheetNamesList.ToArray, ","))
        End Sub

        <Test> Public Sub ChartSheetIndex()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestFileName As String
            TestFileName = TestFiles.TestFileChartSheet01.FullName
            eppeo = Me.CreateInstance(TestFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.AreEqual(0, eppeo.ChartSheetIndex("chart"))
            ClassicAssert.AreEqual(-1, eppeo.ChartSheetIndex("data"))
        End Sub

        <Test> Public Sub AddSheet()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestControllingToolFileName As String = TestFiles.TestFileGrund01.FullName
            Dim TestSheet As String = "Grunddaten"

            Dim BeforeSheet As String = "Grunddaten"
            Dim SheetNameTopPosition As String = "SheetOnTop"
            Dim SheetNameBottomPosition As String = "SheetOnBottom"
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Dim ExpectedSheetNamesList, NewSheetNamesList As List(Of String)
            ExpectedSheetNamesList = eppeo.SheetNames
            ExpectedSheetNamesList.Add(SheetNameBottomPosition)
            ExpectedSheetNamesList.Insert(0, SheetNameTopPosition)

            eppeo.AddSheet(SheetNameBottomPosition)
            eppeo.AddSheet(SheetNameTopPosition, BeforeSheet)
            NewSheetNamesList = eppeo.SheetNames
            ClassicAssert.AreEqual(ExpectedSheetNamesList.ToArray, NewSheetNamesList.ToArray)
        End Sub

        ''' <summary>
        ''' Verifies that structural column/row insertion moves cell contents and updates formulas, cross-sheet references and named-range formulas when the engine supports automatic reference updates.
        ''' Example: inserting a column before B changes B1=10 to C1=10 and formula D1=B1 to E1=C1.
        ''' </summary>
        <Test> Public Sub StructuralChanges_InsertColumnAndRow_UpdateFormulaReferences()
            Dim TestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "StructuralChangesFormulaReferences.xlsx")

            Dim workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Try
                    workbook.AddColumn("Data", 1, 1, True)
                Catch ex As NotSupportedException
                    ClassicAssert.That(workbook.EngineName, [Is].Not.EqualTo("Microsoft Excel (2013 or higher)"))
                    Return
                End Try
                ClassicAssert.AreEqual(10, workbook.LookupCellValue(Of Integer)("Data", 0, 2, FormulaCalculationMode.EngineDefault), "B1 must move to C1")
                ClassicAssert.AreEqual("C1", workbook.LookupCellFormula("Data", 0, 4), "Formula moved from D1 to E1 and must reference moved B1/C1")
                ClassicAssert.AreEqual("SUM(C1:D1)", workbook.LookupCellFormula("Data", 0, 5), "Range formula moved from E1 to F1 and must reference moved B1:C1/C1:D1")
                ClassicAssert.AreEqual("DATA!C1", workbook.LookupCellFormula("Refs", 0, 0).Replace("'", "").ToUpperInvariant, "Cross-sheet single-cell reference must follow Data!B1 to Data!C1")
                ClassicAssert.AreEqual("SUM(DATA!C1:D1)", workbook.LookupCellFormula("Refs", 0, 1).Replace("'", "").ToUpperInvariant, "Cross-sheet range reference must follow Data!B1:C1 to Data!C1:D1")
            Finally
                workbook.Close()
            End Try

            workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                workbook.AddRow("Data", 1, 1, True)
                ClassicAssert.AreEqual(11, workbook.LookupCellValue(Of Integer)("Data", 2, 1, FormulaCalculationMode.EngineDefault), "Row 2 must move to row 3")
                ClassicAssert.AreEqual("B3", workbook.LookupCellFormula("Data", 2, 3), "Formula moved from D2 to D3 and must reference moved B2/B3")
                ClassicAssert.AreEqual("SUM(B3:C3)", workbook.LookupCellFormula("Data", 2, 4), "Range formula moved from E2 to E3 and must reference moved row")
                ClassicAssert.AreEqual("SUM(DataValues)", workbook.LookupCellFormula("Refs", 1, 0), "Named range formula must stay syntactically stable")
            Finally
                workbook.Close()
            End Try
        End Sub

        ''' <summary>
        ''' Verifies that structural column/row removal shifts remaining cells and updates formulas when automatic reference updates are requested.
        ''' Example: removing column C keeps B1=10 in B1 and moves formula D1=B1 to C1=B1.
        ''' </summary>
        <Test> Public Sub StructuralChanges_RemoveColumnAndRow_UpdateFormulaReferences()
            Dim TestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "StructuralChangesFormulaReferences.xlsx")

            Dim workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Try
                    workbook.RemoveColumns("Data", 2, 1, True)
                Catch ex As NotSupportedException
                    ClassicAssert.That(workbook.EngineName, [Is].Not.EqualTo("Microsoft Excel (2013 or higher)"))
                    Return
                End Try
                ClassicAssert.AreEqual(10, workbook.LookupCellValue(Of Integer)("Data", 0, 1, FormulaCalculationMode.EngineDefault), "B1 must remain in B1 when deleting C")
                ClassicAssert.AreEqual("B1", workbook.LookupCellFormula("Data", 0, 2), "Formula moved from D1 to C1 and must still reference B1")
                ClassicAssert.That(workbook.LookupCellFormula("Data", 0, 3), [Is].AnyOf("SUM(B1)", "SUM(B1:B1)"), "Range formula moved from E1 to D1 and must shrink after deleting C")
            Finally
                workbook.Close()
            End Try

            workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                workbook.RemoveRows("Data", 2, 1, True)
                ClassicAssert.AreEqual(11, workbook.LookupCellValue(Of Integer)("Data", 1, 1, FormulaCalculationMode.EngineDefault), "Row 2 must remain in row 2 when deleting row 3")
                ClassicAssert.AreEqual("B2", workbook.LookupCellFormula("Data", 1, 3), "Formula in D2 must still reference B2")
                ClassicAssert.AreEqual("SUM(B2:C2)", workbook.LookupCellFormula("Data", 1, 4), "Range formula in E2 must still reference row 2")
            Finally
                workbook.Close()
            End Try
        End Sub

        ''' <summary>
        ''' Verifies insertion/removal of partial cell ranges for supported engines and requires unsupported engines to report this explicitly.
        ''' Examples: inserting 1x1 at B1 shifts B1=10 to C1; inserting 1x3 shifts B1=10 to E1; inserting 3x5 shifts B1=10 to G1 or B4 depending on shift direction.
        ''' </summary>
        <Test> Public Sub StructuralChanges_CellInsertRemove_UpdateFormulaReferencesOrReportUnsupported()
            Dim TestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "StructuralChangesFormulaReferences.xlsx")

            Dim workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Try
                    workbook.AddCells("Data", 0, 1, 1, 1, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsRight, True)
                    ClassicAssert.AreEqual(10, workbook.LookupCellValue(Of Integer)("Data", 0, 2, FormulaCalculationMode.EngineDefault), "B1 must move right to C1")
                Catch ex As NotSupportedException
                    ClassicAssert.That(workbook.EngineName, [Is].Not.EqualTo("Microsoft Excel (2013 or higher)"))
                End Try
            Finally
                workbook.Close()
            End Try

            workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Try
                    workbook.AddCells("Data", 0, 1, 1, 3, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsRight, True)
                    ClassicAssert.AreEqual(10, workbook.LookupCellValue(Of Integer)("Data", 0, 4, FormulaCalculationMode.EngineDefault), "B1 must move right to E1 when inserting 3 cells")
                    ClassicAssert.AreEqual(20, workbook.LookupCellValue(Of Integer)("Data", 0, 5, FormulaCalculationMode.EngineDefault), "C1 must move right to F1 when inserting 3 cells")
                Catch ex As NotSupportedException
                    ClassicAssert.That(workbook.EngineName, [Is].Not.EqualTo("Microsoft Excel (2013 or higher)"))
                End Try
            Finally
                workbook.Close()
            End Try

            workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Try
                    workbook.AddCells("Data", 0, 1, 3, 1, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsDown, True)
                    ClassicAssert.AreEqual(10, workbook.LookupCellValue(Of Integer)("Data", 3, 1, FormulaCalculationMode.EngineDefault), "B1 must move down to B4 when inserting 3 cells")
                    ClassicAssert.AreEqual(11, workbook.LookupCellValue(Of Integer)("Data", 4, 1, FormulaCalculationMode.EngineDefault), "B2 must move down to B5 when inserting 3 cells")
                Catch ex As NotSupportedException
                    ClassicAssert.That(workbook.EngineName, [Is].Not.EqualTo("Microsoft Excel (2013 or higher)"))
                End Try
            Finally
                workbook.Close()
            End Try

            workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Try
                    workbook.AddCells("Data", 0, 1, 3, 5, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsRight, True)
                    ClassicAssert.AreEqual(10, workbook.LookupCellValue(Of Integer)("Data", 0, 6, FormulaCalculationMode.EngineDefault), "B1 must move right to G1 when inserting a 3x5 range")
                    ClassicAssert.AreEqual(20, workbook.LookupCellValue(Of Integer)("Data", 0, 7, FormulaCalculationMode.EngineDefault), "C1 must move right to H1 when inserting a 3x5 range")
                    ClassicAssert.AreEqual("G1", workbook.LookupCellFormula("Data", 0, 8), "Formula from D1 must move right and reference moved B1")
                    ClassicAssert.AreEqual("SUM(G1:H1)", workbook.LookupCellFormula("Data", 0, 9), "Formula from E1 must move right and reference moved B1:C1")
                Catch ex As NotSupportedException
                    ClassicAssert.That(workbook.EngineName, [Is].Not.EqualTo("Microsoft Excel (2013 or higher)"))
                End Try
            Finally
                workbook.Close()
            End Try

            workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Try
                    workbook.AddCells("Data", 0, 1, 3, 5, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsDown, True)
                    ClassicAssert.AreEqual(10, workbook.LookupCellValue(Of Integer)("Data", 3, 1, FormulaCalculationMode.EngineDefault), "B1 must move down to B4 when inserting a 3x5 range")
                    ClassicAssert.AreEqual(20, workbook.LookupCellValue(Of Integer)("Data", 3, 2, FormulaCalculationMode.EngineDefault), "C1 must move down to C4 when inserting a 3x5 range")
                    ClassicAssert.AreEqual("B4", workbook.LookupCellFormula("Data", 3, 3), "Formula from D1 must move down and reference moved B1")
                    ClassicAssert.AreEqual("SUM(B4:C4)", workbook.LookupCellFormula("Data", 3, 4), "Formula from E1 must move down and reference moved B1:C1")
                Catch ex As NotSupportedException
                    ClassicAssert.That(workbook.EngineName, [Is].Not.EqualTo("Microsoft Excel (2013 or higher)"))
                End Try
            Finally
                workbook.Close()
            End Try

            workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Try
                    workbook.AddCells("Data", 0, 1, 1, 1, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsDown, True)
                    ClassicAssert.AreEqual(10, workbook.LookupCellValue(Of Integer)("Data", 1, 1, FormulaCalculationMode.EngineDefault), "B1 must move down to B2")
                Catch ex As NotSupportedException
                    ClassicAssert.That(workbook.EngineName, [Is].Not.EqualTo("Microsoft Excel (2013 or higher)"))
                End Try
            Finally
                workbook.Close()
            End Try

            workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Try
                    workbook.RemoveCells("Data", 0, 1, 1, 1, ExcelDataOperationsBase.CellRemoveShiftDirection.ShiftCellsLeft, True)
                    ClassicAssert.AreEqual(20, workbook.LookupCellValue(Of Integer)("Data", 0, 1, FormulaCalculationMode.EngineDefault), "C1 must move left to B1")
                Catch ex As NotSupportedException
                    ClassicAssert.That(workbook.EngineName, [Is].Not.EqualTo("Microsoft Excel (2013 or higher)"))
                End Try
            Finally
                workbook.Close()
            End Try

            workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Try
                    workbook.RemoveCells("Data", 0, 1, 1, 1, ExcelDataOperationsBase.CellRemoveShiftDirection.ShiftCellsUp, True)
                    ClassicAssert.AreEqual(11, workbook.LookupCellValue(Of Integer)("Data", 0, 1, FormulaCalculationMode.EngineDefault), "B2 must move up to B1")
                Catch ex As NotSupportedException
                    ClassicAssert.That(workbook.EngineName, [Is].Not.EqualTo("Microsoft Excel (2013 or higher)"))
                End Try
            Finally
                workbook.Close()
            End Try
        End Sub

        ' Reports recalculated values from each installed engine against the same saved Excel formula caches.
        <Test, Explicit("Reports Excel formula coverage for the selected engine.")>
        Public Sub ReportsFormulaReferenceCoverageAgainstExcel()
            FormulaReferenceCoverage.Report(ExpectedEngineName,
                Function(path, options) CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options), AddressOf ReadFormulaReferenceResult)
        End Sub

        ''' <summary>Reads a recalculated result for the Excel reference coverage report.</summary>
        Protected Overridable Function ReadFormulaReferenceResult(workbook As ExcelDataOperationsBase, address As ExcelCell) As Object
            Return workbook.LookupCellValueAsObject(address, FormulaCalculationMode.CalculateIfMissing)
        End Function

        ' Reports which Excel structural behaviors each installed engine reproduces on the same XLSX.
        <TestCaseSource(GetType(StructuralReferenceCoverage), NameOf(StructuralReferenceCoverage.Cases))>
        Public Sub StructuralReferenceCoverageAgainstExcel(scenario As String)
            Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", StructuralReferenceCoverage.FixtureName)
            CompareStructuralWorkbookWithExcel(source, scenario,
                Function(workbook, output) StructuralReferenceCoverage.CompareWithExcel(workbook, scenario, output))
        End Sub

        <Test>
        Public Sub EmbeddedChartPlacementCoverageAgainstExcel(<Values(True, False)> vertical As Boolean,
            <Values("DeleteBefore", "DeleteAfter", "DeleteInside", "DeleteAll", "InsertBefore", "InsertInside", "InsertAfter")> operation As String)
            Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", EmbeddedChartReferenceCoverage.FixtureName)
            CompareStructuralWorkbookWithExcel(source, operation & If(vertical, " rows", " columns"),
                Function(workbook, output) EmbeddedChartReferenceCoverage.CompareWithExcel(workbook, output, vertical, operation))
        End Sub

        <Test>
        Public Sub EmbeddedChartPlacement_DefaultProtectsKnownDifferences(<Values(True, False)> vertical As Boolean,
            <Values("DeleteAll", "InsertInside")> operation As String)
            Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", EmbeddedChartReferenceCoverage.FixtureName)
            Dim workbook = Me.CreateInstance(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile,
                New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                If TypeOf workbook Is MsExcelDataOperations Then
                    Assert.DoesNotThrow(Sub() EmbeddedChartReferenceCoverage.ApplyEdit(workbook, vertical, operation))
                Else
                    Dim failure = Assert.Throws(Of StructuralReferenceCompatibilityException)(
                        Sub() EmbeddedChartReferenceCoverage.ApplyEdit(workbook, vertical, operation))
                    Assert.That(failure.Message, Does.Contain("embedded chart placement"))
                    Assert.That(failure.Message, Does.Contain(NameOf(ExcelDataOperationsOptions.AllowKnownStructuralReferenceDifferences)))
                    Assert.That(workbook.LookupCellValue(Of String)("Dashboard", 19, 9, FormulaCalculationMode.EngineDefault),
                                [Is].EqualTo("Worksheet marker"))
                End If
            Finally
                workbook.Close()
            End Try
        End Sub

        ' Uses the same database, criteria, and field arguments for each installed engine.
        <TestCase(False, False)>
        <TestCase(True, False)>
        <TestCase(False, True)>
        <TestCase(True, True)>
        Public Sub DatabaseReferenceCoverageAgainstExcel(insertColumn As Boolean, includeCachedResults As Boolean)
            Dim source = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
            Try
                DatabaseReferenceCoverage.CreateFixture(source, includeCachedResults)
                Dim scenario = If(insertColumn, "Database and criteria after row and column insertion", "Database and criteria after row insertion")
                scenario &= If(includeCachedResults, " with saved results", " without saved results")
                CompareStructuralWorkbookWithExcel(source, scenario,
                    Function(workbook, output) DatabaseReferenceCoverage.CompareWithExcel(workbook, output, insertColumn))
            Finally
                IO.File.Delete(source)
            End Try
        End Sub

        ' Records each engine's behavior with local and external references in the same formulas.
        <Test>
        Public Sub WorkbookReferences_EditTargetMatchesExcel()
            Dim directory = IO.Path.Combine(IO.Path.GetTempPath(), "ExcelOps-WorkbookLinks-" & Guid.NewGuid().ToString("N"))
            IO.Directory.CreateDirectory(directory)
            Try
                WorkbookReferenceCoverage.CopyPair(directory)
                Dim source = IO.Path.Combine(directory, WorkbookReferenceCoverage.TargetName)
                CompareStructuralWorkbookWithExcel(source, "Edit the destination of workbook links",
                    Function(workbook, output)
                        ' Save in the same directory so the relative link keeps the same meaning.
                        Dim destination = IO.Path.Combine(directory, IO.Path.GetFileName(output))
                        Try
                            WorkbookReferenceCoverage.EditTarget(workbook)
                            workbook.SaveCopyAs(destination, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                            workbook.Close()
                            Return WorkbookReferenceCoverage.CompareEditedTargetWithExcel(destination)
                        Catch ex As NotSupportedException
                            Return New List(Of String) From {ex.Message}
                        End Try
                    End Function)
            Finally
                IO.Directory.Delete(directory, True)
            End Try
        End Sub

        ' Both Spire adapters rewrite external addresses as if they were on the edited sheet.
        <Test>
        Public Sub WorkbookReferences_DefaultProtectsExternalAddresses()
            Dim directory = IO.Path.Combine(IO.Path.GetTempPath(), "ExcelOps-WorkbookLinks-" & Guid.NewGuid().ToString("N"))
            IO.Directory.CreateDirectory(directory)
            Try
                WorkbookReferenceCoverage.CopyPair(directory)
                Dim source = IO.Path.Combine(directory, WorkbookReferenceCoverage.TargetName)
                Dim workbook = Me.CreateInstance(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile,
                                                 New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                Try
                    If workbook.EngineName.EndsWith("Spire.Xls", StringComparison.Ordinal) Then
                        Dim before = workbook.LookupCellFormula(WorkbookReferenceCoverage.ChecksSheet, 0, 0)
                        Dim failure = Assert.Throws(Of StructuralReferenceCompatibilityException)(Sub() WorkbookReferenceCoverage.EditTarget(workbook))
                        Assert.That(failure.Message, Does.Contain("external workbook"))
                        Assert.That(failure.Message, Does.Contain(NameOf(ExcelDataOperationsOptions.AllowKnownStructuralReferenceDifferences)))
                        Assert.That(workbook.LookupCellFormula(WorkbookReferenceCoverage.ChecksSheet, 0, 0), [Is].EqualTo(before))
                    Else
                        Assert.DoesNotThrow(Sub() WorkbookReferenceCoverage.EditTarget(workbook))
                    End If
                Finally
                    workbook.Close()
                End Try
            Finally
                IO.Directory.Delete(directory, True)
            End Try
        End Sub

        ' Exercises the guards independently of the comparison suite's explicit opt-in.
        <TestCase("Data", 1)>
        <TestCase("Data", 2)>
        <TestCase("Data", 3)>
        <TestCase("Data", 4)>
        <TestCase("Data", 6)>
        <TestCase("Data", 7)>
        <TestCase("PlainTable", 3)>
        <TestCase("PlainTable", 4)>
        <TestCase("PlainTable", 6)>
        <TestCase("O'Brien Merge", 3)>
        <TestCase("O'Brien Merge", 5)>
        Public Sub StructuralChanges_DefaultGuardsKnownRowInsertionDifferences(sheetName As String, row As Integer)
            Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", StructuralReferenceCoverage.FixtureName)
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
            Dim workbook = Me.CreateInstance(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
            Try
                Dim mustReject As Boolean
                Select Case workbook.EngineName
                    Case "Epplus 4 (LGPL)"
                        mustReject = True
                    Case "Epplus (Polyform license edition)"
                        mustReject = (sheetName = "Data" AndAlso row <= 6) OrElse row = 3
                    Case "Spire.Xls", "FreeSpire.Xls"
                        mustReject = (sheetName = "Data" AndAlso row <= 6) OrElse sheetName = "PlainTable"
                End Select
                If mustReject Then
                    Dim before = workbook.LookupCellFormula("Checks", 1, 0)
                    Dim valueBefore = workbook.LookupCellValueAsObject(sheetName, row, 2, FormulaCalculationMode.EngineDefault)
                    options.AllowKnownStructuralReferenceDifferences = True
                    Dim failure = Assert.Throws(Of StructuralReferenceCompatibilityException)(Sub() workbook.AddRow(sheetName, row, 1, True))
                    Assert.That(failure.Message, Does.Contain(NameOf(options.AllowKnownStructuralReferenceDifferences)))
                    If sheetName = "Data" AndAlso row = 4 AndAlso workbook.EngineName <> "Epplus 4 (LGPL)" Then
                        Assert.That(failure.Message, Does.Contain("name"))
                    End If
                    Assert.That(workbook.LookupCellFormula("Checks", 1, 0), [Is].EqualTo(before))
                    Assert.That(workbook.LookupCellValueAsObject(sheetName, row, 2, FormulaCalculationMode.EngineDefault), [Is].EqualTo(valueBefore))
                Else
                    Assert.DoesNotThrow(Sub() workbook.AddRow(sheetName, row, 1, True))
                End If
            Finally
                workbook.Close()
            End Try
        End Sub

        <TestCase(0)>
        <TestCase(2)>
        <TestCase(4)>
        Public Sub StructuralChanges_DefaultGuardsKnownMergedRangeColumnDifferences(column As Integer)
            Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", StructuralReferenceCoverage.FixtureName)
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
            Dim workbook = Me.CreateInstance(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
            Try
                Dim insert As TestDelegate = Sub() workbook.AddColumn("O'Brien Merge", column, 1, True)
                If workbook.EngineName = "Epplus 4 (LGPL)" OrElse (column < 4 AndAlso Not TypeOf workbook Is MsExcelDataOperations) Then
                    Dim failure = Assert.Throws(Of StructuralReferenceCompatibilityException)(insert)
                    Assert.That(failure.Message, Does.Contain("apostrophe").Or.Contain("merged range"))
                Else
                    Assert.DoesNotThrow(insert)
                End If
            Finally
                workbook.Close()
            End Try
        End Sub

        ' A caller can explicitly allow the edit while keeping the engine's formula-update mode.
        <Test>
        Public Sub StructuralChanges_OptInRunsKnownIncompatibleEdit()
            Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", StructuralReferenceCoverage.FixtureName)
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .AllowKnownStructuralReferenceDifferences = True
            }
            Dim workbook = Me.CreateInstance(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
            Try
                Dim before = workbook.LookupCellValue(Of Integer)("Data", 4, 2, FormulaCalculationMode.EngineDefault)
                Assert.That(before, [Is].Not.Zero)
                workbook.AddRow("Data", 4, 1, True)
                Assert.That(workbook.LookupCellValue(Of Integer)("Data", 5, 2, FormulaCalculationMode.EngineDefault), [Is].EqualTo(before))
                If TypeOf workbook Is EpplusFreeExcelDataOperations Then
                    Assert.Throws(Of NotSupportedException)(
                        Sub() workbook.AddCells("Data", 4, 1, 1, 3, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsDown, True))
                    Assert.Throws(Of NotSupportedException)(
                        Sub() workbook.RemoveCells("Data", 4, 1, 1, 3, ExcelDataOperationsBase.CellRemoveShiftDirection.ShiftCellsUp, True))
                ElseIf TypeOf workbook Is EpplusPolyformExcelDataOperations Then
                    workbook.AddCells("Data", 4, 1, 1, 3, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsDown, True)
                    Assert.That(workbook.LookupCellValue(Of Integer)("Data", 6, 2, FormulaCalculationMode.EngineDefault), [Is].EqualTo(before))
                    workbook.RemoveCells("Data", 4, 1, 1, 3, ExcelDataOperationsBase.CellRemoveShiftDirection.ShiftCellsUp, True)
                    Assert.That(workbook.LookupCellValue(Of Integer)("Data", 5, 2, FormulaCalculationMode.EngineDefault), [Is].EqualTo(before))
                End If
            Finally
                workbook.Close()
            End Try
        End Sub

        ' A partial shift that cuts through a merge has different behavior in Spire and in Excel.
        <Test>
        Public Sub StructuralChanges_DefaultGuardsKnownPartialShiftDifferences()
            Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", StructuralReferenceCoverage.FixtureName)
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
            Dim workbook = Me.CreateInstance(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
            Try
                Const sheet As String = "O'Brien Merge"
                Dim insert As TestDelegate = Sub() workbook.AddCells(sheet, 3, 1, 1, 2, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsDown, True)
                If workbook.EngineName.EndsWith("Spire.Xls", StringComparison.Ordinal) Then
                    Dim failure = Assert.Throws(Of StructuralReferenceCompatibilityException)(insert)
                    Assert.That(failure.Message, Does.Contain("divides a merged range"))
                    Dim removal = Assert.Throws(Of StructuralReferenceCompatibilityException)(
                        Sub() workbook.RemoveCells(sheet, 3, 1, 1, 2, ExcelDataOperationsBase.CellRemoveShiftDirection.ShiftCellsUp, True))
                    Assert.That(removal.Message, Does.Contain("divides a merged range"))
                ElseIf TypeOf workbook Is EpplusFreeExcelDataOperations OrElse TypeOf workbook Is EpplusPolyformExcelDataOperations Then
                    Assert.Catch(Of NotSupportedException)(insert)
                Else
                    Assert.DoesNotThrow(insert)
                End If
            Finally
                workbook.Close()
            End Try
        End Sub

        Private Sub CompareStructuralWorkbookWithExcel(source As String, scenario As String,
                                                       compare As Func(Of ExcelDataOperationsBase, String, List(Of String)))
            Dim output = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .AllowKnownStructuralReferenceDifferences = True
            }
            Dim workbook = Me.CreateInstance(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
            Try
                Dim differences = compare(workbook, output)
                If differences.Count = 0 Then
                    TestContext.Out.WriteLine(scenario & " matches Excel.")
                Else
                    Dim details = String.Join(Environment.NewLine, differences)
                    If TypeOf workbook Is MsExcelDataOperations Then
                        Assert.Fail(details)
                    Else
                        Assert.Inconclusive(details)
                    End If
                End If
            Finally
                If Not workbook.IsClosed Then workbook.Close()
                IO.File.Delete(output)
            End Try
        End Sub

        ' A supported whole-axis edit must rewrite both local and cross-sheet formulas.
        <TestCase(True, "B3")>
        <TestCase(False, "C2")>
        Public Sub StructuralChanges_InsertAxisUpdatesLocalAndCrossSheetReferences(vertical As Boolean, movedReference As String)
            Dim workbook = Me.CreateInstance(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile,
                New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile))
            Try
                Dim data = workbook.SheetNames()(0)
                workbook.AddSheet("Check")
                workbook.WriteCellValue(data, 1, 1, 22)
                workbook.WriteCellFormula(data, 3, 3, "B2", False)
                workbook.WriteCellFormula("Check", 0, 0, "'" & data & "'!B2", False)
                If vertical Then
                    workbook.AddRow(data, 1, 1, True)
                Else
                    workbook.AddColumn(data, 1, 1, True)
                End If
                Assert.That(workbook.LookupCellFormula(data, If(vertical, 4, 3), If(vertical, 3, 4)), [Is].EqualTo(movedReference))
                Assert.That(workbook.LookupCellFormula("Check", 0, 0).Replace("'", ""), [Is].EqualTo(data & "!" & movedReference))
            Finally
                workbook.Close()
            End Try
        End Sub

        ''' <summary>
        ''' Verifies that Open XML accepts edits without reference updates and that single-mode engines reject them.
        ''' </summary>
        <Test> Public Sub StructuralChanges_ExplicitFormulaReferenceUpdateMode(<Values(False, True)> allowDifferences As Boolean)
            Dim TestFile As String = TestEnvironment.FullPathOfExistingTestFile("test_data", "StructuralChangesFormulaReferences.xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .AllowKnownStructuralReferenceDifferences = allowDifferences
            }
            Dim workbook = Me.CreateInstance(TestFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
            Try
                Dim edits As TestDelegate() = {
                    Sub() workbook.AddColumn("Data", 1, 1, False),
                    Sub() workbook.AddRow("Data", 1, 1, False),
                    Sub() workbook.RemoveColumns("Data", 1, 1, False),
                    Sub() workbook.RemoveRows("Data", 1, 1, False)
                }
                For Each edit In edits
                    If TypeOf workbook Is OpenXmlExcelDataOperations Then
                        Assert.DoesNotThrow(edit)
                    Else
                        Assert.Throws(Of NotSupportedException)(edit)
                    End If
                Next
            Finally
                workbook.Close()
            End Try
        End Sub

        ''' <summary>
        ''' Replays the sample-app scenario in-memory, persists it to a temporary file and checks whether the formula in H2 matches the requested reference-update behavior.
        ''' Example: adding three columns before D changes E2=SUM(A2:D2) to H2=SUM(A2:G2) when updates are supported and requested.
        ''' </summary>
        <Test> Public Sub StructuralChanges_AddColumnSampleFormulaReferenceMode(<Values(True, False)> updateFormulasAndReferences As Boolean)
            Dim tempFile As String = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "CompuMaster.Excel.StructuralChanges." & Guid.NewGuid().ToString("N") & ".xlsx")

            Dim workbook As T = Nothing
            Try
                workbook = Me.CreateInstance(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile))
                workbook.CalculationModuleDisabled = True
                Dim firstSheetName As String = workbook.SheetNames()(0)
                workbook.WriteCellValue(Of Integer)(firstSheetName, 0, 0, 123)
                workbook.WriteCellValue(Of Double)(New ExcelCell(firstSheetName, "B1", ExcelCell.ValueTypes.All), 456.123)
                workbook.WriteCellFormula(firstSheetName, 0, 2, "SUM(A1:B1)", True)
                workbook.WriteCellFormula(firstSheetName, 0, 3, "SUM(A1:B1)", False)
                workbook.WriteCellFormula(firstSheetName, 1, 4, "SUM(A2:D2)", False)

                Try
                    workbook.AddColumn(firstSheetName, 3, 3, updateFormulasAndReferences)
                Catch ex As NotSupportedException
                    TestContext.WriteLine(workbook.EngineName & " doesn't support AddColumn with updateFormulasAndReferences = " & updateFormulasAndReferences.ToString())
                    Return
                End Try

                workbook.SaveAs(tempFile, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)

                Dim expectedFormula As String = If(updateFormulasAndReferences, "SUM(A2:G2)", "SUM(A2:D2)")
                Dim actualFormula As String = workbook.LookupCellFormula(firstSheetName, 1, 7)
                ClassicAssert.AreEqual(expectedFormula, actualFormula, "Formula in H2 must match the requested formula/reference update mode")
            Finally
                If workbook IsNot Nothing AndAlso workbook.IsClosed = False Then
                    workbook.Close()
                End If
                If System.IO.File.Exists(tempFile) Then
                    System.IO.File.Delete(tempFile)
                End If
            End Try
        End Sub

        <Test> Public Sub AllFormulasOfWorkbook()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestControllingToolFileName As String
            Dim AllFormulas As List(Of ExcelOps.TextTableCell)

            TestControllingToolFileName = TestFiles.TestFileGrund01.FullName
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            AllFormulas = eppeo.AllFormulasOfWorkbook
            Console.WriteLine("Test file: " & TestControllingToolFileName)
            ClassicAssert.NotZero(AllFormulas.Count)

            Dim ReferencesFromTestSheet As List(Of TextTableCell) = ExcelOps.Tools.FormulasWithSheetReferencesFromSheet("Kostenplanung", AllFormulas, eppeo.SheetNames.ToArray)
            System.Console.WriteLine("## Formulas of Kostenplanung targetting other sheets in workbook")
            For MyFormulaCounter As Integer = 0 To ReferencesFromTestSheet.Count - 1
                System.Console.WriteLine(ReferencesFromTestSheet(MyFormulaCounter).ToString)
            Next
            ClassicAssert.NotZero(ReferencesFromTestSheet.Count)
            ClassicAssert.IsTrue(ExcelOps.Tools.ContainsFormulasWithSheetReferencesFromSheet("Kostenplanung", AllFormulas, eppeo.SheetNames.ToArray))
            ClassicAssert.IsFalse(ExcelOps.Tools.ContainsFormulasWithSheetReferencesFromSheet("Grunddaten", AllFormulas, eppeo.SheetNames.ToArray))

            System.Console.WriteLine()
            System.Console.WriteLine("## Formulas of sheets in workbook targetting Grunddaten")
            Dim ReferencesToTestSheet As List(Of TextTableCell) = ExcelOps.Tools.FormulasWithSheetReferencesToSheet(AllFormulas, "Grunddaten", Nothing)
            For MyFormulaCounter As Integer = 0 To ReferencesToTestSheet.Count - 1
                System.Console.WriteLine(ReferencesToTestSheet(MyFormulaCounter).ToString)
            Next
            ClassicAssert.NotZero(ReferencesToTestSheet.Count)
            ClassicAssert.IsTrue(ExcelOps.Tools.ContainsFormulasWithSheetReferencesToSheet(AllFormulas, "Grunddaten", Nothing))
        End Sub

        <Test> Public Sub CellWithError()
            Dim wb As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestFiles.TestFileGrund02.FullName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Dim SheetName As String = wb.SheetNames(0)

            wb.WriteCellFormula(SheetName, 0, 0, "B2", False)
            wb.RecalculateCell(SheetName, 0, 0, False)
            ClassicAssert.AreEqual(Nothing, wb.LookupCellErrorValue(SheetName, 0, 0))

            wb.WriteCellFormula(SheetName, 0, 0, "1/1", False)
            wb.RecalculateCell(SheetName, 0, 0, False)
            ClassicAssert.AreEqual(Nothing, wb.LookupCellErrorValue(SheetName, 0, 0))
            ClassicAssert.AreEqual(1, wb.LookupCellValue(Of Integer)(SheetName, 0, 0, FormulaCalculationMode.EngineDefault))

            wb.WriteCellFormula(SheetName, 0, 0, "INVALIDFUNCTION(B2)", False)
            wb.RecalculateCell(SheetName, 0, 0, False)
            ClassicAssert.AreEqual("#NAME?", wb.LookupCellErrorValue(SheetName, 0, 0))

            wb.WriteCellFormula(SheetName, 0, 0, "1/0", False)
            wb.RecalculateCell(SheetName, 0, 0, False)
            ClassicAssert.AreEqual("#DIV/0!", wb.LookupCellErrorValue(SheetName, 0, 0))

            wb.WriteCellFormula(SheetName, 0, 0, "B2/0", False)
            wb.RecalculateCell(SheetName, 0, 0, False)
            ClassicAssert.AreEqual("#DIV/0!", wb.LookupCellErrorValue(SheetName, 0, 0))

            Select Case GetType(T)
                Case GetType(EpplusFreeExcelDataOperations), GetType(EpplusPolyformExcelDataOperations)
                    'bug in Epplus engine
                    ClassicAssert.Ignore("Bugs in Epplus formula manager engine")
                Case Else
                    wb.WriteCellFormula(SheetName, 0, 0, "A0", False)
                    wb.RecalculateCell(SheetName, 0, 0, False)
                    ClassicAssert.AreEqual("#NAME?", wb.LookupCellErrorValue(SheetName, 0, 0))
            End Select
        End Sub

        <Test> Public Sub LookupLastCellAddress()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestControllingToolFileName As String = TestFiles.TestFileGrund01.FullName
            Dim TestSheet As String = "Grunddaten"

            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.AreEqual("E40", eppeo.LookupLastCell(TestSheet).Address)
            ClassicAssert.AreEqual(39, eppeo.LookupLastRowIndex(TestSheet))
            ClassicAssert.AreEqual(4, eppeo.LookupLastColumnIndex(TestSheet))

            eppeo.WriteCellValue(Of String)(New ExcelCell(TestSheet, "J50", ExcelCell.ValueTypes.All), "Content! :-)")
            ClassicAssert.AreEqual("J50", eppeo.LookupLastCell(TestSheet).Address)
            ClassicAssert.AreEqual(49, eppeo.LookupLastRowIndex(TestSheet))
            ClassicAssert.AreEqual(9, eppeo.LookupLastColumnIndex(TestSheet))

            TestControllingToolFileName = TestFiles.TestFileMergedCells.FullName
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            TestSheet = "MergedCellsTest"
            ClassicAssert.AreEqual("C3", eppeo.LookupLastCell(TestSheet).Address)
            ClassicAssert.AreEqual(2, eppeo.LookupLastRowIndex(TestSheet))
            ClassicAssert.AreEqual(2, eppeo.LookupLastColumnIndex(TestSheet))

            TestControllingToolFileName = TestFiles.TestFileLastCellDetection01.FullName
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            TestSheet = "LastCellDetection01"
            ClassicAssert.AreEqual("GD59", eppeo.LookupLastCell(TestSheet).Address)
            ClassicAssert.AreEqual(58, eppeo.LookupLastRowIndex(TestSheet))
            ClassicAssert.AreEqual(185, eppeo.LookupLastColumnIndex(TestSheet))
        End Sub

        <Test> Public Sub LookupLastContentCellAddress()
            Dim eppeo As ExcelOps.ExcelDataOperationsBase
            Dim TestControllingToolFileName As String = TestFiles.TestFileGrund01.FullName
            Dim TestSheet As String = "Grunddaten"

            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.AreEqual("E40", eppeo.LookupLastContentCell(TestSheet).Address)
            ClassicAssert.AreEqual(39, eppeo.LookupLastContentRowIndex(TestSheet))
            ClassicAssert.AreEqual(4, eppeo.LookupLastContentColumnIndex(TestSheet))

            eppeo.WriteCellValue(Of String)(New ExcelCell(TestSheet, "I49", ExcelCell.ValueTypes.All), "content :-)")
            eppeo.WriteCellValue(Of String)(New ExcelCell(TestSheet, "J50", ExcelCell.ValueTypes.All), "")
            ClassicAssert.AreEqual("I49", eppeo.LookupLastContentCell(TestSheet).Address)
            ClassicAssert.AreEqual(48, eppeo.LookupLastContentRowIndex(TestSheet))
            ClassicAssert.AreEqual(8, eppeo.LookupLastContentColumnIndex(TestSheet))

            TestControllingToolFileName = TestFiles.TestFileMergedCells.FullName
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            TestSheet = "MergedCellsTest"
            ClassicAssert.AreEqual("C3", eppeo.LookupLastContentCell(TestSheet).Address)
            ClassicAssert.AreEqual(2, eppeo.LookupLastContentRowIndex(TestSheet))
            ClassicAssert.AreEqual(2, eppeo.LookupLastContentColumnIndex(TestSheet))

            TestControllingToolFileName = TestFiles.TestFileLastCellDetection01.FullName
            eppeo = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            TestSheet = "LastCellDetection01"
            ClassicAssert.AreEqual("GD59", eppeo.LookupLastContentCell(TestSheet).Address)
            ClassicAssert.AreEqual(58, eppeo.LookupLastContentRowIndex(TestSheet))
            ClassicAssert.AreEqual(185, eppeo.LookupLastContentColumnIndex(TestSheet))
        End Sub

        <Test>
        Public Sub LookupLastCellIncludesFormattingOutsideTheContentBounds()
            VerifyLastCellIncludesFormatting(Function(path, options) CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options))
        End Sub

        Friend Shared Sub VerifyLastCellIncludesFormatting(open As Func(Of String, ExcelDataOperationsOptions, ExcelDataOperationsBase))
            Dim path = IO.Path.Combine(IO.Path.GetTempPath(), "excel-format-bounds-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Try
                Using fixture As New OpenXmlExcelDataOperations(path, ExcelDataOperationsBase.OpenMode.CreateFile,
                        New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile))
                    Dim sheet = fixture.WorkSheetNames().Single()
                    fixture.WriteCellValue(sheet, 3, 0, "value")
                    fixture.WriteCellFormula(sheet, 1, 4, "2+3", False)
                    fixture.ApplyCellFormatting(New ExcelRange(sheet, "T40"), New ExcelCellFormatting With {.Bold = True})
                    fixture.Save(ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
                Dim workbook = open(path, options)
                Try
                    Dim sheet = workbook.WorkSheetNames().Single()
                    Assert.That(workbook.IsEmptyCell(sheet, 39, 19), [Is].True)
                    Assert.That(workbook.LookupLastCell(sheet).Address, [Is].EqualTo("T40"))
                    Assert.That(workbook.LookupLastRowIndex(sheet), [Is].EqualTo(39))
                    Assert.That(workbook.LookupLastColumnIndex(sheet), [Is].EqualTo(19))
                    Assert.That(workbook.LookupLastContentCell(sheet).Address, [Is].EqualTo("E4"))
                    Assert.That(workbook.LookupLastContentRowIndex(sheet), [Is].EqualTo(3))
                    Assert.That(workbook.LookupLastContentColumnIndex(sheet), [Is].EqualTo(4))
                Finally
                    workbook.Close()
                End Try
            Finally
                IO.File.Delete(path)
            End Try
        End Sub

        Protected Delegate Sub TestInCultureContextAction()

        Protected Sub TestInCultureContext(cultureName As String, testMethod As TestInCultureContextAction)
            Dim OriginCulture = System.Threading.Thread.CurrentThread.CurrentCulture
            Try
                Select Case cultureName
                    Case "", "invariant"
                        System.Threading.Thread.CurrentThread.CurrentCulture = System.Globalization.CultureInfo.InvariantCulture
                    Case Else
                        System.Threading.Thread.CurrentThread.CurrentCulture = System.Globalization.CultureInfo.GetCultureInfo(cultureName)
                End Select
                TestInCultureContext_AssignCurrentThreadCulture()
                testMethod()
            Finally
                System.Threading.Thread.CurrentThread.CurrentCulture = OriginCulture
                TestInCultureContext_AssignCurrentThreadCulture()
            End Try
        End Sub

        ''' <summary>
        ''' Assign current thread's culture to excel engine, if it requires additional steps after culture change (e.g. MS Excel)
        ''' </summary>
        Protected Overridable Sub TestInCultureContext_AssignCurrentThreadCulture()
        End Sub

        Protected Const PlaceHolderDecimalSeparator As String = "▲"c
        Protected Const PlaceHolderGroupSeparator As String = "▪"c

        Private Function ExpectedResultInCultureContextAndPlateformLineBreakEncoding(expectedRawMatrix As String) As String
            Return expectedRawMatrix.
                Replace(PlaceHolderDecimalSeparator, System.Threading.Thread.CurrentThread.CurrentCulture.NumberFormat.NumberDecimalSeparator).
                Replace(PlaceHolderGroupSeparator, System.Threading.Thread.CurrentThread.CurrentCulture.NumberFormat.NumberGroupSeparator).
                Replace(ControlChars.CrLf, System.Environment.NewLine)
        End Function

        <Test> Public Overridable Sub SheetContentMatrix_StaticOrCalculatedValues(<Values("invariant", "de-DE")> cultureName As String)
            Dim ExpectedMatrix As String
            Dim TestControllingToolFileName As String = TestFiles.TestFileGrund01.FullName
            Dim TestSheet As String = "Grunddaten"

            TestInCultureContext(
                cultureName,
                Sub()
                    Dim eppeo As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

                    ExpectedMatrix =
                         "# |A                           |B        |C  |D     |E    " & ControlChars.CrLf &
                         "--+----------------------------+---------+---+------+-----" & ControlChars.CrLf &
                         "1 |Jahr                        |2019     |   |      |False" & ControlChars.CrLf &
                         "2 |Geschäftsjahr von           |         |bis|      |     " & ControlChars.CrLf &
                         "3 |Aktueller Monat             |1        |   |Januar|     " & ControlChars.CrLf &
                         "4 |                            |         |   |      |     " & ControlChars.CrLf &
                         "5 |Name Betrieb                |Test     |   |      |     " & ControlChars.CrLf &
                         "6 |                            |         |   |      |     " & ControlChars.CrLf &
                         "7 |Arbeitgeberanteile in %     |         |   |      |     " & ControlChars.CrLf &
                         "8 |Chef: 14▲09                 |         |   |      |     " & ControlChars.CrLf &
                         "9 |Büroangestellte: 20▲00      |         |   |      |     " & ControlChars.CrLf &
                         "10|Produktivkraft: 25▲00       |         |   |      |     " & ControlChars.CrLf &
                         "11|Azubi / Aushilfen: 33▲00    |         |   |      |     " & ControlChars.CrLf &
                         "12|                            |         |   |      |     " & ControlChars.CrLf &
                         "13|Berechnung Jahresarbeitszeit|         |   |      |     " & ControlChars.CrLf &
                         "14|Tage / Jahr:                |365      |   |      |     " & ControlChars.CrLf &
                         "15|Wochenendtage               |104      |   |      |     " & ControlChars.CrLf &
                         "16|=Zahltage:                  |261      |   |      |     " & ControlChars.CrLf &
                         "17|Wochenarbeitszeit           |40       |   |      |     " & ControlChars.CrLf &
                         "18|Tagesarbeitszeit:           |8        |   |      |     " & ControlChars.CrLf &
                         "19|Normallohnstunden / Jahr:   |2▪088▲00 |   |      |     " & ControlChars.CrLf &
                         "20|                            |         |   |      |     " & ControlChars.CrLf &
                         "21|                            |         |   |      |     " & ControlChars.CrLf &
                         "22|                            |         |   |      |     " & ControlChars.CrLf &
                         "23|1                           |Januar   |   |      |     " & ControlChars.CrLf &
                         "24|2                           |Februar  |   |      |     " & ControlChars.CrLf &
                         "25|3                           |März     |   |      |     " & ControlChars.CrLf &
                         "26|4                           |April    |   |      |     " & ControlChars.CrLf &
                         "27|5                           |Mai      |   |      |     " & ControlChars.CrLf &
                         "28|6                           |Juni     |   |      |     " & ControlChars.CrLf &
                         "29|7                           |Juli     |   |      |     " & ControlChars.CrLf &
                         "30|8                           |August   |   |      |     " & ControlChars.CrLf &
                         "31|9                           |September|   |      |     " & ControlChars.CrLf &
                         "32|10                          |Oktober  |   |      |     " & ControlChars.CrLf &
                         "33|11                          |November |   |      |     " & ControlChars.CrLf &
                         "34|12                          |Dezember |   |      |     " & ControlChars.CrLf &
                         "35|Zusammensetzung AG Anteile  |         |   |      |     " & ControlChars.CrLf &
                         "36|Krankenkasse                |2▲8      |   |      |     " & ControlChars.CrLf &
                         "37|Rentenkasse                 |8        |   |      |     " & ControlChars.CrLf &
                         "38|Pflegekasse                 |1▲4      |   |      |     " & ControlChars.CrLf &
                         "39|Krankengeld                 |0▲25     |   |      |     " & ControlChars.CrLf &
                         "40|                            |12▲45    |   |      |     " & ControlChars.CrLf
                    Me.AssertSheetContentMatrix(eppeo, TestSheet, ExcelOps.ExcelDataOperationsBase.MatrixContent.StaticOrCalculatedValues, ExpectedResultInCultureContextAndPlateformLineBreakEncoding(ExpectedMatrix))
                End Sub)
        End Sub

        <Test> Public Overridable Sub SheetContentMatrix_StaticValues(<Values("invariant", "de-DE")> cultureName As String)
            Dim ExpectedMatrix As String
            Dim TestControllingToolFileName As String = TestFiles.TestFileGrund01.FullName
            Dim TestSheet As String = "Grunddaten"

            TestInCultureContext(
                cultureName,
                Sub()
                    Dim eppeo As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

                    ExpectedMatrix =
                                 "# |A                           |B        |C  |D |E    " & ControlChars.CrLf &
                                 "--+----------------------------+---------+---+--+-----" & ControlChars.CrLf &
                                 "1 |Jahr                        |2019     |   |  |False" & ControlChars.CrLf &
                                 "2 |Geschäftsjahr von           |         |bis|  |     " & ControlChars.CrLf &
                                 "3 |Aktueller Monat             |1        |   |  |     " & ControlChars.CrLf &
                                 "4 |                            |         |   |  |     " & ControlChars.CrLf &
                                 "5 |Name Betrieb                |Test     |   |  |     " & ControlChars.CrLf &
                                 "6 |                            |         |   |  |     " & ControlChars.CrLf &
                                 "7 |Arbeitgeberanteile in %     |         |   |  |     " & ControlChars.CrLf &
                                 "8 |Chef: 14▲09                 |         |   |  |     " & ControlChars.CrLf &
                                 "9 |Büroangestellte: 20▲00      |         |   |  |     " & ControlChars.CrLf &
                                 "10|Produktivkraft: 25▲00       |         |   |  |     " & ControlChars.CrLf &
                                 "11|Azubi / Aushilfen: 33▲00    |         |   |  |     " & ControlChars.CrLf &
                                 "12|                            |         |   |  |     " & ControlChars.CrLf &
                                 "13|Berechnung Jahresarbeitszeit|         |   |  |     " & ControlChars.CrLf &
                                 "14|Tage / Jahr:                |365      |   |  |     " & ControlChars.CrLf &
                                 "15|Wochenendtage               |         |   |  |     " & ControlChars.CrLf &
                                 "16|=Zahltage:                  |         |   |  |     " & ControlChars.CrLf &
                                 "17|Wochenarbeitszeit           |40       |   |  |     " & ControlChars.CrLf &
                                 "18|Tagesarbeitszeit:           |         |   |  |     " & ControlChars.CrLf &
                                 "19|Normallohnstunden / Jahr:   |         |   |  |     " & ControlChars.CrLf &
                                 "20|                            |         |   |  |     " & ControlChars.CrLf &
                                 "21|                            |         |   |  |     " & ControlChars.CrLf &
                                 "22|                            |         |   |  |     " & ControlChars.CrLf &
                                 "23|1                           |Januar   |   |  |     " & ControlChars.CrLf &
                                 "24|2                           |Februar  |   |  |     " & ControlChars.CrLf &
                                 "25|3                           |März     |   |  |     " & ControlChars.CrLf &
                                 "26|4                           |April    |   |  |     " & ControlChars.CrLf &
                                 "27|5                           |Mai      |   |  |     " & ControlChars.CrLf &
                                 "28|6                           |Juni     |   |  |     " & ControlChars.CrLf &
                                 "29|7                           |Juli     |   |  |     " & ControlChars.CrLf &
                                 "30|8                           |August   |   |  |     " & ControlChars.CrLf &
                                 "31|9                           |September|   |  |     " & ControlChars.CrLf &
                                 "32|10                          |Oktober  |   |  |     " & ControlChars.CrLf &
                                 "33|11                          |November |   |  |     " & ControlChars.CrLf &
                                 "34|12                          |Dezember |   |  |     " & ControlChars.CrLf &
                                 "35|Zusammensetzung AG Anteile  |         |   |  |     " & ControlChars.CrLf &
                                 "36|Krankenkasse                |2▲8      |   |  |     " & ControlChars.CrLf &
                                 "37|Rentenkasse                 |8        |   |  |     " & ControlChars.CrLf &
                                 "38|Pflegekasse                 |1▲4      |   |  |     " & ControlChars.CrLf &
                                 "39|Krankengeld                 |0▲25     |   |  |     " & ControlChars.CrLf
                    Me.AssertSheetContentMatrix(eppeo, TestSheet, ExcelOps.ExcelDataOperationsBase.MatrixContent.StaticValues, ExpectedResultInCultureContextAndPlateformLineBreakEncoding(ExpectedMatrix))
                End Sub)
        End Sub

        <Test> Public Overridable Sub SheetContentMatrix_Formulas(<Values("invariant", "de-DE")> cultureName As String)
            Dim ExpectedMatrix As String
            Dim TestControllingToolFileName As String = TestFiles.TestFileGrund01.FullName
            Dim TestSheet As String = "Grunddaten"

            TestInCultureContext(
                cultureName,
                Sub()
                    Dim eppeo As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

                    ExpectedMatrix =
                                 "# |A |B            |C |D                                  " & ControlChars.CrLf &
                                 "--+--+-------------+--+-----------------------------------" & ControlChars.CrLf &
                                 "1 |  |             |  |                                   " & ControlChars.CrLf &
                                 "2 |  |             |  |                                   " & ControlChars.CrLf &
                                 "3 |  |             |  |=INDEX(B23:B34,MATCH(B3,A23:A34,0))" & ControlChars.CrLf &
                                 "4 |  |             |  |                                   " & ControlChars.CrLf &
                                 "5 |  |             |  |                                   " & ControlChars.CrLf &
                                 "6 |  |             |  |                                   " & ControlChars.CrLf &
                                 "7 |  |             |  |                                   " & ControlChars.CrLf &
                                 "8 |  |             |  |                                   " & ControlChars.CrLf &
                                 "9 |  |             |  |                                   " & ControlChars.CrLf &
                                 "10|  |             |  |                                   " & ControlChars.CrLf &
                                 "11|  |             |  |                                   " & ControlChars.CrLf &
                                 "12|  |             |  |                                   " & ControlChars.CrLf &
                                 "13|  |             |  |                                   " & ControlChars.CrLf &
                                 "14|  |             |  |                                   " & ControlChars.CrLf &
                                 "15|  |=2*52        |  |                                   " & ControlChars.CrLf &
                                 "16|  |=B14-B15     |  |                                   " & ControlChars.CrLf &
                                 "17|  |             |  |                                   " & ControlChars.CrLf &
                                 "18|  |=B17/5       |  |                                   " & ControlChars.CrLf &
                                 "19|  |=B18*B16     |  |                                   " & ControlChars.CrLf &
                                 "20|  |             |  |                                   " & ControlChars.CrLf &
                                 "21|  |             |  |                                   " & ControlChars.CrLf &
                                 "22|  |             |  |                                   " & ControlChars.CrLf &
                                 "23|  |             |  |                                   " & ControlChars.CrLf &
                                 "24|  |             |  |                                   " & ControlChars.CrLf &
                                 "25|  |             |  |                                   " & ControlChars.CrLf &
                                 "26|  |             |  |                                   " & ControlChars.CrLf &
                                 "27|  |             |  |                                   " & ControlChars.CrLf &
                                 "28|  |             |  |                                   " & ControlChars.CrLf &
                                 "29|  |             |  |                                   " & ControlChars.CrLf &
                                 "30|  |             |  |                                   " & ControlChars.CrLf &
                                 "31|  |             |  |                                   " & ControlChars.CrLf &
                                 "32|  |             |  |                                   " & ControlChars.CrLf &
                                 "33|  |             |  |                                   " & ControlChars.CrLf &
                                 "34|  |             |  |                                   " & ControlChars.CrLf &
                                 "35|  |             |  |                                   " & ControlChars.CrLf &
                                 "36|  |             |  |                                   " & ControlChars.CrLf &
                                 "37|  |             |  |                                   " & ControlChars.CrLf &
                                 "38|  |             |  |                                   " & ControlChars.CrLf &
                                 "39|  |             |  |                                   " & ControlChars.CrLf &
                                 "40|  |=SUM(B36:B39)|  |                                   " & ControlChars.CrLf
                    Me.AssertSheetContentMatrix(eppeo, TestSheet, ExcelOps.ExcelDataOperationsBase.MatrixContent.Formulas, ExpectedResultInCultureContextAndPlateformLineBreakEncoding(ExpectedMatrix))
                End Sub)
        End Sub

        <Test> Public Overridable Sub SheetContentMatrix_FormattedText(<Values("en-US", "invariant", "de-DE")> cultureName As String)
            Dim ExpectedMatrix As String
            Dim TestControllingToolFileName As String = TestFiles.TestFileGrund01.FullName
            Dim TestSheet As String = "Grunddaten"

            TestInCultureContext(
                cultureName,
                Sub()
                    Dim eppeo As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

                    ExpectedMatrix =
                         "# |A                           |B        |C  |D     |E    " & ControlChars.CrLf &
                         "--+----------------------------+---------+---+------+-----" & ControlChars.CrLf &
                         "1 |Jahr                        |2019     |   |      |False" & ControlChars.CrLf &
                         "2 |Geschäftsjahr von           |         |bis|      |     " & ControlChars.CrLf &
                         "3 |Aktueller Monat             |1        |   |Januar|     " & ControlChars.CrLf &
                         "4 |                            |         |   |      |     " & ControlChars.CrLf &
                         "5 |Name Betrieb                |Test     |   |      |     " & ControlChars.CrLf &
                         "6 |                            |         |   |      |     " & ControlChars.CrLf &
                         "7 |Arbeitgeberanteile in %     |         |   |      |     " & ControlChars.CrLf &
                         "8 |Chef: 14▲09                 |         |   |      |     " & ControlChars.CrLf &
                         "9 |Büroangestellte: 20▲00      |         |   |      |     " & ControlChars.CrLf &
                         "10|Produktivkraft: 25▲00       |         |   |      |     " & ControlChars.CrLf &
                         "11|Azubi / Aushilfen: 33▲00    |         |   |      |     " & ControlChars.CrLf &
                         "12|                            |         |   |      |     " & ControlChars.CrLf &
                         "13|Berechnung Jahresarbeitszeit|         |   |      |     " & ControlChars.CrLf &
                         "14|Tage / Jahr:                |365      |   |      |     " & ControlChars.CrLf &
                         "15|Wochenendtage               |104      |   |      |     " & ControlChars.CrLf &
                         "16|=Zahltage:                  |261      |   |      |     " & ControlChars.CrLf &
                         "17|Wochenarbeitszeit           |40       |   |      |     " & ControlChars.CrLf &
                         "18|Tagesarbeitszeit:           |8        |   |      |     " & ControlChars.CrLf &
                         "19|Normallohnstunden / Jahr:   |2▪088▲00 |   |      |     " & ControlChars.CrLf &
                         "20|                            |         |   |      |     " & ControlChars.CrLf &
                         "21|                            |         |   |      |     " & ControlChars.CrLf &
                         "22|                            |         |   |      |     " & ControlChars.CrLf &
                         "23|1                           |Januar   |   |      |     " & ControlChars.CrLf &
                         "24|2                           |Februar  |   |      |     " & ControlChars.CrLf &
                         "25|3                           |März     |   |      |     " & ControlChars.CrLf &
                         "26|4                           |April    |   |      |     " & ControlChars.CrLf &
                         "27|5                           |Mai      |   |      |     " & ControlChars.CrLf &
                         "28|6                           |Juni     |   |      |     " & ControlChars.CrLf &
                         "29|7                           |Juli     |   |      |     " & ControlChars.CrLf &
                         "30|8                           |August   |   |      |     " & ControlChars.CrLf &
                         "31|9                           |September|   |      |     " & ControlChars.CrLf &
                         "32|10                          |Oktober  |   |      |     " & ControlChars.CrLf &
                         "33|11                          |November |   |      |     " & ControlChars.CrLf &
                         "34|12                          |Dezember |   |      |     " & ControlChars.CrLf &
                         "35|Zusammensetzung AG Anteile  |         |   |      |     " & ControlChars.CrLf &
                         "36|Krankenkasse                |2▲8      |   |      |     " & ControlChars.CrLf &
                         "37|Rentenkasse                 |8        |   |      |     " & ControlChars.CrLf &
                         "38|Pflegekasse                 |1▲4      |   |      |     " & ControlChars.CrLf &
                         "39|Krankengeld                 |0▲25     |   |      |     " & ControlChars.CrLf &
                         "40|                            |12▲45    |   |      |     " & ControlChars.CrLf
                    ClassicAssert.AreEqual(12.45.ToString, eppeo.LookupCellFormattedText(TestSheet, 40 - 1, 2 - 1))
                    Me.AssertSheetContentMatrix(eppeo, TestSheet, ExcelOps.ExcelDataOperationsBase.MatrixContent.FormattedText, ExpectedResultInCultureContextAndPlateformLineBreakEncoding(ExpectedMatrix))
                End Sub)
        End Sub

        <Test> Public Overridable Sub SheetContentMatrix_FormulaOrFormattedText(<Values("invariant", "de-DE")> cultureName As String)
            Dim ExpectedMatrix As String
            Dim TestControllingToolFileName As String = TestFiles.TestFileGrund01.FullName
            Dim TestSheet As String = "Grunddaten"

            TestInCultureContext(
                cultureName,
                Sub()
                    Dim eppeo As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

                    ExpectedMatrix =
                         "# |A                           |B            |C  |D                                  |E    " & ControlChars.CrLf &
                         "--+----------------------------+-------------+---+-----------------------------------+-----" & ControlChars.CrLf &
                         "1 |Jahr                        |2019         |   |                                   |False" & ControlChars.CrLf &
                         "2 |Geschäftsjahr von           |             |bis|                                   |     " & ControlChars.CrLf &
                         "3 |Aktueller Monat             |1            |   |=INDEX(B23:B34,MATCH(B3,A23:A34,0))|     " & ControlChars.CrLf &
                         "4 |                            |             |   |                                   |     " & ControlChars.CrLf &
                         "5 |Name Betrieb                |Test         |   |                                   |     " & ControlChars.CrLf &
                         "6 |                            |             |   |                                   |     " & ControlChars.CrLf &
                         "7 |Arbeitgeberanteile in %     |             |   |                                   |     " & ControlChars.CrLf &
                         "8 |Chef: 14▲09                 |             |   |                                   |     " & ControlChars.CrLf &
                         "9 |Büroangestellte: 20▲00      |             |   |                                   |     " & ControlChars.CrLf &
                         "10|Produktivkraft: 25▲00       |             |   |                                   |     " & ControlChars.CrLf &
                         "11|Azubi / Aushilfen: 33▲00    |             |   |                                   |     " & ControlChars.CrLf &
                         "12|                            |             |   |                                   |     " & ControlChars.CrLf &
                         "13|Berechnung Jahresarbeitszeit|             |   |                                   |     " & ControlChars.CrLf &
                         "14|Tage / Jahr:                |365          |   |                                   |     " & ControlChars.CrLf &
                         "15|Wochenendtage               |=2*52        |   |                                   |     " & ControlChars.CrLf &
                         "16|=Zahltage:                  |=B14-B15     |   |                                   |     " & ControlChars.CrLf &
                         "17|Wochenarbeitszeit           |40           |   |                                   |     " & ControlChars.CrLf &
                         "18|Tagesarbeitszeit:           |=B17/5       |   |                                   |     " & ControlChars.CrLf &
                         "19|Normallohnstunden / Jahr:   |=B18*B16     |   |                                   |     " & ControlChars.CrLf &
                         "20|                            |             |   |                                   |     " & ControlChars.CrLf &
                         "21|                            |             |   |                                   |     " & ControlChars.CrLf &
                         "22|                            |             |   |                                   |     " & ControlChars.CrLf &
                         "23|1                           |Januar       |   |                                   |     " & ControlChars.CrLf &
                         "24|2                           |Februar      |   |                                   |     " & ControlChars.CrLf &
                         "25|3                           |März         |   |                                   |     " & ControlChars.CrLf &
                         "26|4                           |April        |   |                                   |     " & ControlChars.CrLf &
                         "27|5                           |Mai          |   |                                   |     " & ControlChars.CrLf &
                         "28|6                           |Juni         |   |                                   |     " & ControlChars.CrLf &
                         "29|7                           |Juli         |   |                                   |     " & ControlChars.CrLf &
                         "30|8                           |August       |   |                                   |     " & ControlChars.CrLf &
                         "31|9                           |September    |   |                                   |     " & ControlChars.CrLf &
                         "32|10                          |Oktober      |   |                                   |     " & ControlChars.CrLf &
                         "33|11                          |November     |   |                                   |     " & ControlChars.CrLf &
                         "34|12                          |Dezember     |   |                                   |     " & ControlChars.CrLf &
                         "35|Zusammensetzung AG Anteile  |             |   |                                   |     " & ControlChars.CrLf &
                         "36|Krankenkasse                |2▲8          |   |                                   |     " & ControlChars.CrLf &
                         "37|Rentenkasse                 |8            |   |                                   |     " & ControlChars.CrLf &
                         "38|Pflegekasse                 |1▲4          |   |                                   |     " & ControlChars.CrLf &
                         "39|Krankengeld                 |0▲25         |   |                                   |     " & ControlChars.CrLf &
                         "40|                            |=SUM(B36:B39)|   |                                   |     " & ControlChars.CrLf
                    Me.AssertSheetContentMatrix(eppeo, TestSheet, ExcelOps.ExcelDataOperationsBase.MatrixContent.FormulaOrFormattedText, ExpectedResultInCultureContextAndPlateformLineBreakEncoding(ExpectedMatrix))
                End Sub)
        End Sub

        Private Sub AssertSheetContentMatrix(eo As ExcelOps.ExcelDataOperationsBase, sheetName As String, matrixContentType As ExcelOps.ExcelDataOperationsBase.MatrixContent, expectedMatrix As String)
            Dim MatrixContentName As String = matrixContentType.ToString
            Dim SheetData As TextTable = eo.SheetContentMatrix(sheetName, matrixContentType)
            SheetData.AutoTrim()
            Console.WriteLine("## Table " & eo.EngineName & " - " & MatrixContentName & " - " & System.Threading.Thread.CurrentThread.CurrentCulture.Name)
            Console.WriteLine(SheetData.ToUIExcelTable)
            Console.WriteLine("## /Table")
            ClassicAssert.AreEqual(expectedMatrix, SheetData.ToUIExcelTable)
        End Sub

        <Test> Public Sub LookupCellValue(<Values("invariant", "de-DE")> cultureName As String)
            Dim TestControllingToolFileName As String = TestFiles.TestFileGrund01.FullName
            Dim TestSheet As String = "Grunddaten"

            TestInCultureContext(
                cultureName,
                Sub()
                    Dim eppeo As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

                    '## Expected matrix like following
                    '"# |A                           |B              |C  |D                                  |E     
                    '"--+----------------------------+---------------+---+-----------------------------------+----- 
                    '"1 |Jahr                        |2019           |   |                                   |False 
                    '"2 |Geschäftsjahr von           |               |bis|                                   |      
                    '"3 |Aktueller Monat             |1              |   |=INDEX(B23:B34,MATCH(B3,A23:A34,0))|      
                    '"4 |                            |               |   |                                   |      
                    '"5 |Name Betrieb                |Test           |   |                                   |      
                    '"6 |                            |               |   |                                   |      
                    '"7 |Arbeitgeberanteile In %     |               |   |                                   |      
                    '"8 |Chef: 14▲09                 |               |   |                                   |      
                    '"9 |Büroangestellte: 20▲00      |               |   |                                   |      
                    '"10|Produktivkraft: 25▲00       |               |   |                                   |      
                    '"11|Azubi / Aushilfen: 33▲00    |               |   |                                   |      
                    '"12|                            |               |   |                                   |      
                    '"13|Berechnung Jahresarbeitszeit|               |   |                                   |      
                    '"14|Tage / Jahr:                |365            |   |                                   |      
                    '"15|Wochenendtage               |=2*52          |   |                                   |      
                    '"16|=Zahltage:                  |=B14-B15       |   |                                   |      
                    '"17|Wochenarbeitszeit           |40             |   |                                   |      
                    '"18|Tagesarbeitszeit:           |=B17/5         |   |                                   |      
                    '"19|Normallohnstunden / Jahr:   |=B18*B16       |   |                                   |      
                    '"20|                            |               |   |                                   |      
                    '"36|Krankenkasse                |2▲8            |   |                                   |      
                    '"37|Rentenkasse                 |8              |   |                                   |      
                    '"38|Pflegekasse                 |1▲4            |   |                                   |      
                    '"39|Krankengeld                 |0▲25           |   |                                   |      
                    '"40|                            |=SUMME(B36:B39)|   |                                   |      

                    'D3
                    ClassicAssert.AreEqual("Januar", eppeo.LookupCellValue(Of String)(New ExcelOps.ExcelCell(TestSheet, "D3", ExcelOps.ExcelCell.ValueTypes.All), FormulaCalculationMode.EngineDefault))
                    ClassicAssert.AreEqual("Januar", eppeo.LookupCellFormattedText(New ExcelOps.ExcelCell(TestSheet, "D3", ExcelOps.ExcelCell.ValueTypes.All)))
                    ClassicAssert.AreEqual("INDEX(B23:B34,MATCH(B3,A23:A34,0))", eppeo.LookupCellFormula(New ExcelOps.ExcelCell(TestSheet, "D3", ExcelOps.ExcelCell.ValueTypes.All)))

                    'A8
                    ClassicAssert.AreEqual(14.09D, eppeo.LookupCellValue(Of Double)(New ExcelOps.ExcelCell(TestSheet, "A8", ExcelOps.ExcelCell.ValueTypes.All), FormulaCalculationMode.EngineDefault))
                    ClassicAssert.AreEqual(ExpectedResultInCultureContextAndPlateformLineBreakEncoding("Chef: 14▲09"), eppeo.LookupCellFormattedText(New ExcelOps.ExcelCell(TestSheet, "A8", ExcelOps.ExcelCell.ValueTypes.All)))
                    ClassicAssert.AreEqual(Nothing, eppeo.LookupCellFormula(New ExcelOps.ExcelCell(TestSheet, "A8", ExcelOps.ExcelCell.ValueTypes.All)))

                    'E1
                    ClassicAssert.AreEqual(False, eppeo.LookupCellValue(Of Boolean)(New ExcelCell(TestSheet, "E1", ExcelCell.ValueTypes.All), FormulaCalculationMode.EngineDefault))
                    ClassicAssert.AreEqual("False", eppeo.LookupCellValue(Of String)(New ExcelCell(TestSheet, "E1", ExcelCell.ValueTypes.All), FormulaCalculationMode.EngineDefault))
                    ClassicAssert.AreEqual("False", eppeo.LookupCellFormattedText(New ExcelCell(TestSheet, "E1", ExcelCell.ValueTypes.All)))
                End Sub)
        End Sub

#Region "ExcelCharting"
        Private Function PrepareAndFillExcelFileWithChart(variantOfImage As Byte) As ExcelOps.ExcelDataOperationsBase
            Dim ExcelFile As String = TestEnvironment.FullPathOfExistingTestFile(TestFiles.TestFileChartSheet01.FullName)
            Dim Workbook = Me.CreateInstance(ExcelFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Select Case variantOfImage
                Case 0 'master
                    Workbook.WriteCellValue(Of String)(New ExcelCell("data", "B1", ExcelCell.ValueTypes.All), "Sample Chart")
                    Workbook.WriteCellValue(Of String)(New ExcelCell("data", "B2", ExcelCell.ValueTypes.All), "Sub title")
                    Workbook.WriteCellValue(Of Integer)(New ExcelCell("data", "B3", ExcelCell.ValueTypes.All), 2022)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "B6", ExcelCell.ValueTypes.All), 1234.56D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "C6", ExcelCell.ValueTypes.All), 2345.67D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "D6", ExcelCell.ValueTypes.All), 3456.78D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "F6", ExcelCell.ValueTypes.All), 4000)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "G6", ExcelCell.ValueTypes.All), 4444.44D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "I6", ExcelCell.ValueTypes.All), 5000D)
                Case 1 'difference at just 1 letter (year number)
                    Workbook.WriteCellValue(Of String)(New ExcelCell("data", "B1", ExcelCell.ValueTypes.All), "Sample Chart")
                    Workbook.WriteCellValue(Of String)(New ExcelCell("data", "B2", ExcelCell.ValueTypes.All), "Sub title")
                    Workbook.WriteCellValue(Of Integer)(New ExcelCell("data", "B3", ExcelCell.ValueTypes.All), 2023) '<-- here is the difference!
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "B6", ExcelCell.ValueTypes.All), 1234.56D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "C6", ExcelCell.ValueTypes.All), 2345.67D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "D6", ExcelCell.ValueTypes.All), 3456.78D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "F6", ExcelCell.ValueTypes.All), 4000)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "G6", ExcelCell.ValueTypes.All), 4444.44D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "I6", ExcelCell.ValueTypes.All), 5000D)
                Case 2 'stronger difference
                    Workbook.WriteCellValue(Of String)(New ExcelCell("data", "B1", ExcelCell.ValueTypes.All), "Sample Chart")
                    Workbook.WriteCellValue(Of String)(New ExcelCell("data", "B2", ExcelCell.ValueTypes.All), "Sub title")
                    Workbook.WriteCellValue(Of Integer)(New ExcelCell("data", "B3", ExcelCell.ValueTypes.All), 2023) '<-- here is the difference!
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "B6", ExcelCell.ValueTypes.All), 934.56D) '<-- here is the difference!
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "C6", ExcelCell.ValueTypes.All), 2345.67D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "D6", ExcelCell.ValueTypes.All), 3456.78D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "F6", ExcelCell.ValueTypes.All), 4300) '<-- here is the difference!
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "G6", ExcelCell.ValueTypes.All), 4444.44D)
                    Workbook.WriteCellValue(Of Decimal)(New ExcelCell("data", "I6", ExcelCell.ValueTypes.All), 5000D)
                Case Else
                    Throw New NotImplementedException
            End Select
#Disable Warning CA1862 ' "StringComparison"-Methodenüberladungen verwenden, um Zeichenfolgenvergleiche ohne Beachtung der Groß-/Kleinschreibung durchzuführen
            If Workbook.CalculationModuleDisabled AndAlso Workbook.EngineName.ToLowerInvariant.Contains("epplus") Then
#Enable Warning CA1862 ' "StringComparison"-Methodenüberladungen verwenden, um Zeichenfolgenvergleiche ohne Beachtung der Groß-/Kleinschreibung durchzuführen
                Workbook.CalculationModuleDisabled = False 'for this test, calculcation module can be re-enabled
            End If
            Workbook.RecalculateAll()
            Return Workbook
        End Function

        <Test>
        Public Sub ExportChartSheetImage()
            Try
                Dim TempFilePng As String = TestEnvironment.FullPathOfDynTestFile(Me.CreateInstanceUninitialized, "excel_test_chart.png")
                Dim MasterImg As System.Drawing.Image
#Disable Warning CA1416
                MasterImg = System.Drawing.Image.FromFile(TestEnvironment.FullPathOfExistingTestFile("test_comparison_masters", "excel_test_chart.png"))

                Dim Workbook = PrepareAndFillExcelFileWithChart(0)
                ClassicAssert.AreEqual(2, Workbook.SheetNames.Count) '"data","chart"
                Dim ChartImage = Workbook.ExportChartSheetImage("chart")

                ChartImage.Save(TempFilePng, System.Drawing.Imaging.ImageFormat.Png)
                System.Console.WriteLine("PNG saved to " & TempFilePng)
                'If Debugger.IsAttached Then IOTools.LaunchFileWithAssociatedApp(TempFilePng)
#Enable Warning CA1416

                If Workbook.EngineName = "Spire.Xls" Then
                    TestImageComparison.AssertImagesAreEqual(MasterImg, ChartImage, 0.023) 'accept difference if it's just the evaluation note in image
                ElseIf Workbook.EngineName = "FreeSpire.Xls" Then
                    TestImageComparison.AssertImagesAreEqual(MasterImg, ChartImage, 0.02) 'accept difference of slightly re-located Y axis descriptions
                Else
                    TestImageComparison.AssertImagesAreEqual(MasterImg, ChartImage)
                End If

                'Now, do the negative test: image must be detected as "is different"
                Dim DifferentChartImage As System.Drawing.Image
                DifferentChartImage = PrepareAndFillExcelFileWithChart(2).ExportChartSheetImage("chart") 'stronger difference
                ClassicAssert.Throws(Of NUnit.Framework.AssertionException)(Sub() TestImageComparison.AssertImagesAreEqual(MasterImg, DifferentChartImage))

                DifferentChartImage = PrepareAndFillExcelFileWithChart(1).ExportChartSheetImage("chart") 'minor difference of just 1 letter 
                ClassicAssert.Throws(Of NUnit.Framework.AssertionException)(Sub() TestImageComparison.AssertImagesAreEqual(MasterImg, DifferentChartImage))
            Catch ex As PlatformNotSupportedException
                'System.Drawing.Common is not supported on platform
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As System.TypeInitializationException
                'The type initializer for 'Gdip' threw an exception.
                '---> System.PlatformNotSupportedException System.Drawing.Common Is Not supported on non-Windows platforms. See https://aka.ms/systemdrawingnonwindows for more information.
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As NotSupportedException
                ClassicAssert.Ignore("EngineNotSupported: " & ex.Message)
            Catch ex As NotImplementedException
                ClassicAssert.Ignore("EngineImplementation missing: " & ex.Message)
            End Try
        End Sub
#End Region

#Region "Excel error values in cells"
        <Test> Public Sub LookupErrorCellValue(<Values("invariant", "de-DE", "en-US")> cultureName As String)
            Dim TestControllingToolFileName As String = TestFiles.TestFileExcelOpsErrorValues.FullName
            Dim TestSheet As String = "Tabelle1"

            TestInCultureContext(
                cultureName,
                Sub()
                    Dim eppeo As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

                    Console.WriteLine(eppeo.SheetContentMatrix(TestSheet, ExcelDataOperationsBase.MatrixContent.Errors).ToUIExcelTable)
                    '## Expected matrix like following
                    '# |A      |B     |C    |D    |E    |F      
                    '--+-------+------+-----+-----+-----+-------
                    '1 |#DIV/0!|#NAME?|#REF!|#REF!|#NUM!|#VALUE!

                    ClassicAssert.AreEqual("#DIV/0!", eppeo.LookupCellErrorValue(New ExcelOps.ExcelCell(TestSheet, "A1", ExcelOps.ExcelCell.ValueTypes.All)))
                    ClassicAssert.AreEqual("#NAME?", eppeo.LookupCellErrorValue(New ExcelOps.ExcelCell(TestSheet, "B1", ExcelOps.ExcelCell.ValueTypes.All)))
                    ClassicAssert.AreEqual("#REF!", eppeo.LookupCellErrorValue(New ExcelOps.ExcelCell(TestSheet, "C1", ExcelOps.ExcelCell.ValueTypes.All)))
                    ClassicAssert.AreEqual("#VALUE!", eppeo.LookupCellErrorValue(New ExcelOps.ExcelCell(TestSheet, "F1", ExcelOps.ExcelCell.ValueTypes.All)))

                    'NOTE: Known expected behaviour for #NUM! error value is differently between the several engines
                    Select Case eppeo.EngineName
                        Case "Spire.Xls", "FreeSpire.Xls", "Epplus (Polyform license edition)"
                            ClassicAssert.AreEqual(Nothing, eppeo.LookupCellErrorValue(New ExcelOps.ExcelCell(TestSheet, "D1", ExcelOps.ExcelCell.ValueTypes.All)))
                            ClassicAssert.Ignore(eppeo.EngineName & " is not fully compatible and doesn't show up with #REF! error value in cell D1 (cell reference to a removed sheet (by EPPlus lib, which doesn't update formulas with #REF! on sheet removal)")
                            'Assert.AreEqual(Nothing, eppeo.LookupCellErrorValue(New ExcelOps.ExcelCell(TestSheet, "E1", ExcelOps.ExcelCell.ValueTypes.All)))
                            'Assert.Ignore(eppeo.EngineName & " is not fully compatible and doesn't show up with #NUM! error value in cell E1 (=SQRT(-1) alias =WURZEL(-1))")
                        Case Else
                            ClassicAssert.AreEqual("#REF!", eppeo.LookupCellErrorValue(New ExcelOps.ExcelCell(TestSheet, "D1", ExcelOps.ExcelCell.ValueTypes.All)))
                            ClassicAssert.AreEqual("#NUM!", eppeo.LookupCellErrorValue(New ExcelOps.ExcelCell(TestSheet, "E1", ExcelOps.ExcelCell.ValueTypes.All)))
                    End Select

                End Sub)
        End Sub

        <Test> Public Sub FindErrorCellsInWorkbook_LookupLastCell()
            Dim TestControllingToolFileName As String = TestFiles.TestFileExcelOpsErrorValues.FullName
            Dim TestSheet As String = "Tabelle1"
            System.Console.WriteLine("Testing XLSX: " & TestControllingToolFileName)
            Dim eppeo As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            ClassicAssert.AreEqual("F1", eppeo.LookupLastCell(TestSheet).Address)
        End Sub

        <Test> Public Sub FindErrorCellsInWorkbook(<Values("invariant", "de-DE", "en-US")> cultureName As String)
            Dim TestControllingToolFileName As String = TestFiles.TestFileExcelOpsErrorValues.FullName
            Dim TestSheet As String = "Tabelle1"

            TestInCultureContext(
                cultureName,
                Sub()
                    Dim eppeo As ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestControllingToolFileName, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

                    ClassicAssert.AreEqual("F1", eppeo.LookupLastCell(TestSheet).Address)
                    Console.WriteLine(eppeo.SheetContentMatrix(TestSheet, ExcelDataOperationsBase.MatrixContent.Errors).ToUIExcelTable)
                    '## Expected matrix like following
                    '# |A      |B     |C    |D    |E    |F      
                    '--+-------+------+-----+-----+-----+-------
                    '1 |#DIV/0!|#NAME?|#REF!|#REF!|#NUM!|#VALUE!

                    ClassicAssert.AreEqual(1, eppeo.FindErrorCellsInWorkbook("#DIV/0!").Count)
                    ClassicAssert.AreEqual(1, eppeo.FindErrorCellsInWorkbook("#NAME?").Count)
                    ClassicAssert.AreEqual(1, eppeo.FindErrorCellsInWorkbook("#VALUE!").Count)

                    'NOTE: Known expected behaviour for #NUM! error value is differently between the several engines
                    Select Case eppeo.EngineName
                        Case "Spire.Xls", "FreeSpire.Xls"
                            ClassicAssert.AreEqual(Nothing, eppeo.LookupCellErrorValue(TestSheet, 0, 3), "D1 >> #REF") 'Error detection not working (correctly) in engine at D1
                            ClassicAssert.AreEqual("#NUM!", eppeo.LookupCellErrorValue(TestSheet, 0, 4), "E1 >> #NUM") 'Error detection not working (correctly) in engine at E1
                            ClassicAssert.AreEqual(1, eppeo.FindErrorCellsInWorkbook("#NUM!").Count)
                            ClassicAssert.AreEqual(1, eppeo.FindErrorCellsInWorkbook("#REF!").Count) 'Error detection not working (correctly) in engine at D1
                            ClassicAssert.AreEqual(5, eppeo.FindErrorCellsInWorkbook().Count)
                            ClassicAssert.Ignore(eppeo.EngineName & " is not fully compatible and doesn't show up with #NUM! error value in cell E1 (=SQRT(-1) alias =WURZEL(-1))")
                        Case "Epplus (Polyform license edition)"
                            ClassicAssert.AreEqual(Nothing, eppeo.LookupCellErrorValue(TestSheet, 0, 3), "D1 >> #REF") 'Error detection not working (correctly) in engine at D1
                            ClassicAssert.AreEqual(1, eppeo.FindErrorCellsInWorkbook("#NUM!").Count)
                            ClassicAssert.AreEqual(1, eppeo.FindErrorCellsInWorkbook("#REF!").Count)
                            ClassicAssert.AreEqual(5, eppeo.FindErrorCellsInWorkbook().Count)
                            ClassicAssert.Ignore(eppeo.EngineName & " is not fully compatible and doesn't show up with #REF! error value in cell D1 (cell reference to a removed sheet (by EPPlus lib, which doesn't update formulas with #REF! on sheet removal)")
                        Case Else
                            ClassicAssert.AreEqual(1, eppeo.FindErrorCellsInWorkbook("#NUM!").Count)
                            ClassicAssert.AreEqual(2, eppeo.FindErrorCellsInWorkbook("#REF!").Count)
                            ClassicAssert.AreEqual(6, eppeo.FindErrorCellsInWorkbook().Count)
                    End Select

                    If eppeo.CalculationModuleDisabled = False Then
                        eppeo.RecalculateAll()
                        eppeo.RecalculateCell(TestSheet, 0, 3)
                        Console.WriteLine("Values after explicit recalculation")
                        Console.WriteLine(eppeo.SheetContentMatrix(TestSheet, ExcelDataOperationsBase.MatrixContent.Errors).ToUIExcelTable)
                    End If
                End Sub)
        End Sub


#End Region

#Region "Excel workbooks with embedded pictures might fail to load/save on different platforms (due to System.Drawing not being accessible, e.g. on Linux with .Net 7"
        ''' <summary>
        ''' Embedded "picture": a chart in diagram sheet
        ''' </summary>
        <Test>
        Public Sub TestFileWithEmbeddedPicture01()
            Try
                Dim ExcelFile As String = TestEnvironment.FullPathOfExistingTestFile(TestFiles.TestFileEmbeddedPicture01.FullName)
                Dim Workbook = Me.CreateInstance(ExcelFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                Dim OutputFile As String = TestEnvironment.FullPathOfDynTestFile(Workbook.GetType, "test_embeddedpicture01.xlsx")
                Workbook.SaveAs(OutputFile, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
            Catch ex As PlatformNotSupportedException
                'System.Drawing.Common is not supported on platform
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As System.TypeInitializationException
                'The type initializer for 'Gdip' threw an exception.
                '---> System.PlatformNotSupportedException System.Drawing.Common Is Not supported on non-Windows platforms. See https://aka.ms/systemdrawingnonwindows for more information.
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As NotSupportedException
                ClassicAssert.Ignore("EngineNotSupported: " & ex.Message)
            Catch ex As NotImplementedException
                ClassicAssert.Ignore("EngineImplementation missing: " & ex.Message)
            End Try
        End Sub

        ''' <summary>
        ''' Embedded "picture": a chart in worksheet
        ''' </summary>
        <Test>
        Public Sub TestFileWithEmbeddedPicture02()
            Try
                Dim ExcelFile As String = TestEnvironment.FullPathOfExistingTestFile(TestFiles.TestFileEmbeddedPicture02.FullName)
                Dim Workbook = Me.CreateInstance(ExcelFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                Dim OutputFile As String = TestEnvironment.FullPathOfDynTestFile(Workbook.GetType, "test_embeddedpicture02.xlsx")
                Workbook.SaveAs(OutputFile, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
            Catch ex As PlatformNotSupportedException
                'System.Drawing.Common is not supported on platform
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As System.TypeInitializationException
                'The type initializer for 'Gdip' threw an exception.
                '---> System.PlatformNotSupportedException System.Drawing.Common Is Not supported on non-Windows platforms. See https://aka.ms/systemdrawingnonwindows for more information.
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As NotSupportedException
                ClassicAssert.Ignore("EngineNotSupported: " & ex.Message)
            Catch ex As NotImplementedException
                ClassicAssert.Ignore("EngineImplementation missing: " & ex.Message)
            End Try
        End Sub

        ''' <summary>
        ''' Embedded static picture
        ''' </summary>
        <Test>
        Public Sub TestFileWithEmbeddedPicture03()
            Try
                Dim ExcelFile As String = TestEnvironment.FullPathOfExistingTestFile(TestFiles.TestFileEmbeddedPicture03.FullName)
                Dim Workbook = Me.CreateInstance(ExcelFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                Dim OutputFile As String = TestEnvironment.FullPathOfDynTestFile(Workbook.GetType, "test_embeddedpicture02.xlsx")
                Workbook.SaveAs(OutputFile, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.DefaultBehaviour)
            Catch ex As PlatformNotSupportedException
                'System.Drawing.Common is not supported on platform
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As System.TypeInitializationException
                'The type initializer for 'Gdip' threw an exception.
                '---> System.PlatformNotSupportedException System.Drawing.Common Is Not supported on non-Windows platforms. See https://aka.ms/systemdrawingnonwindows for more information.
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As NotSupportedException
                ClassicAssert.Ignore("EngineNotSupported: " & ex.Message)
            Catch ex As NotImplementedException
                ClassicAssert.Ignore("EngineImplementation missing: " & ex.Message)
            End Try
        End Sub
#End Region

#Region "Circular references behaviour"
        <Test>
        Public Sub TestFileWithCircularReference01_LoadWithCalculationEngineDefault()
            Try
                Dim ExcelFile As String = TestEnvironment.FullPathOfExistingTestFile(TestFiles.TestFileCircularReference01.FullName)
                Dim Workbook As T

                Dim CatchedEx As Exception = Nothing
                Try
                    Workbook = Me.CreateInstance(ExcelFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                Catch ex As Exception
                    CatchedEx = ex
                    Workbook = Me.CreateInstanceUninitialized()
                End Try
                Select Case Workbook.EngineName
                    Case "Epplus 4 (LGPL)"
                        ClassicAssert.Multiple(
                            Sub()
                                ClassicAssert.AreEqual(True, Workbook.DefaultCalculationOptions.DisableCalculationEngine, "DefaultCalculationOptions.DisableCalculationEngine")
                                ClassicAssert.AreEqual(False, Workbook.DefaultCalculationOptions.DisableInitialCalculation, "DefaultCalculationOptions.DisableInitialCalculation")
                                ClassicAssert.AreEqual(True, Workbook.CalculationModuleDisabled, "CalculationModuleDisabled")
                                ClassicAssert.AreEqual(True, Workbook.AutoCalculationEnabledWorkbookSetting, "AutoCalculationEnabledWorkbookSetting")
                                ClassicAssert.AreEqual(True, Workbook.AutoCalculationOnLoad, "AutoCalculationOnLoad")
                                ClassicAssert.AreEqual(False, Workbook.AutoCalculationOnLoadEffectively, "AutoCalculationOnLoadEffectively")
                                ClassicAssert.Null(CatchedEx)
                                ClassicAssert.NotNull(Workbook.FilePath)
                            End Sub)
                    Case Else
                        Console.WriteLine("Workbook.EngineName=" & Workbook.EngineName)
                        ClassicAssert.Multiple(
                            Sub()
                                ClassicAssert.AreEqual(False, Workbook.DefaultCalculationOptions.DisableCalculationEngine, "DefaultCalculationOptions.DisableCalculationEngine")
                                ClassicAssert.AreEqual(False, Workbook.DefaultCalculationOptions.DisableInitialCalculation, "DefaultCalculationOptions.DisableInitialCalculation")
                                ClassicAssert.AreEqual(False, Workbook.CalculationModuleDisabled, "CalculationModuleDisabled")
                                ClassicAssert.AreEqual(True, Workbook.AutoCalculationEnabledWorkbookSetting, "AutoCalculationEnabledWorkbookSetting")
                                ClassicAssert.AreEqual(True, Workbook.AutoCalculationOnLoad, "AutoCalculationOnLoad")
                                ClassicAssert.AreEqual(True, Workbook.AutoCalculationOnLoadEffectively, "AutoCalculationOnLoadEffectively")
                                ClassicAssert.Null(CatchedEx)
                                ClassicAssert.NotNull(Workbook.FilePath)
                            End Sub)
                End Select
            Catch ex As PlatformNotSupportedException
                'System.Drawing.Common is not supported on platform
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As System.TypeInitializationException
                'The type initializer for 'Gdip' threw an exception.
                '---> System.PlatformNotSupportedException System.Drawing.Common Is Not supported on non-Windows platforms. See https://aka.ms/systemdrawingnonwindows for more information.
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As NotSupportedException
                ClassicAssert.Ignore("EngineNotSupported: " & ex.Message)
            Catch ex As NotImplementedException
                ClassicAssert.Ignore("EngineImplementation missing: " & ex.Message)
            End Try
        End Sub

        <Test>
        Public Sub TestFileWithCircularReference01_LoadAndResaveWithDisabledCalculationEngine()
            Try
                Dim ExcelFile As String = TestEnvironment.FullPathOfExistingTestFile(TestFiles.TestFileCircularReference01.FullName)
                Dim Workbook As T = Me.CreateInstance(ExcelFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions("", True, True, True))
                Dim OutputFile As String = TestEnvironment.FullPathOfDynTestFile(Workbook.GetType, "test_circularref01_rewritten.xlsx")
                Workbook.SaveAs(OutputFile, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
            Catch ex As PlatformNotSupportedException
                'System.Drawing.Common is not supported on platform
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As System.TypeInitializationException
                'The type initializer for 'Gdip' threw an exception.
                '---> System.PlatformNotSupportedException System.Drawing.Common Is Not supported on non-Windows platforms. See https://aka.ms/systemdrawingnonwindows for more information.
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As NotSupportedException
                ClassicAssert.Ignore("EngineNotSupported: " & ex.Message)
            Catch ex As NotImplementedException
                ClassicAssert.Ignore("EngineImplementation missing: " & ex.Message)
            End Try
        End Sub

        <Test>
        Public Sub TestFileWithCircularReference01_LoadAndRecalculateOnEnabledCalculationEngine()
            Try
                Dim ExcelFile As String = TestEnvironment.FullPathOfExistingTestFile(TestFiles.TestFileCircularReference01.FullName)
                Dim Workbook As T = Me.CreateInstance(ExcelFile, ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions("", True, True, False))
                Dim CatchedEx As Exception = Nothing
                Try
                    If Workbook.CalculationModuleDisabled = False Then
                        Workbook.RecalculateAll()
                    End If
                Catch ex As Exception
                    CatchedEx = ex
                End Try
                Select Case Workbook.EngineName
                    Case Else
                        Console.WriteLine("Workbook.EngineName=" & Workbook.EngineName)
                        ClassicAssert.Null(CatchedEx)
                End Select

            Catch ex As PlatformNotSupportedException
                'System.Drawing.Common is not supported on platform
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As System.TypeInitializationException
                'The type initializer for 'Gdip' threw an exception.
                '---> System.PlatformNotSupportedException System.Drawing.Common Is Not supported on non-Windows platforms. See https://aka.ms/systemdrawingnonwindows for more information.
                'just ignore AutoFit feature
                ClassicAssert.Ignore("PlatformNotSupported: " & ex.Message)
            Catch ex As NotSupportedException
                ClassicAssert.Ignore("EngineNotSupported: " & ex.Message)
            Catch ex As NotImplementedException
                ClassicAssert.Ignore("EngineImplementation missing: " & ex.Message)
            End Try
        End Sub
#End Region

#Region "HTML exports"
        ''' <summary>
        ''' Compares each exported reference cell with colors captured from Microsoft Excel.
        ''' </summary>
        <TestCase("Legacy", "file", False)>
        <TestCase("Office", "file", False)>
        <TestCase("Office2013", "file", False)>
        <TestCase("Ion", "file", False)>
        <TestCase("Red", "file", False)>
        <TestCase("Red", "bytes", False)>
        <TestCase("Red", "stream", False)>
        <TestCase("Red", "file", True)>
        Public Sub HtmlExportThemeColorsMatchExcelReferences(themeVariant As String, inputMode As String, useDirectRgb As Boolean)
            If inputMode <> "file" AndAlso GetType(T) Is GetType(ExcelOps.MsExcelDataOperations) Then
                ClassicAssert.Ignore("Microsoft Excel does not support byte-array or stream workbook inputs.")
            End If
            Dim fileName = "HtmlExportThemeExcel" & themeVariant & ".xlsx"
            Dim filePath = TestEnvironment.FullPathOfExistingTestFile("test_data", fileName)
            Dim references = ReadHtmlThemeReferences(fileName)
            ClassicAssert.That(references.Count, [Is].EqualTo(39), "Reference cases must not silently disappear.")
            Using algorithm = System.Security.Cryptography.SHA256.Create(), input = System.IO.File.OpenRead(filePath)
                Dim actualHash = BitConverter.ToString(algorithm.ComputeHash(input)).Replace("-", "")
                For Each reference In references
                    ClassicAssert.That(actualHash, [Is].EqualTo(reference("WorkbookSha256")), "Workbook changed after Excel reference capture: " & fileName)
                Next
            End Using

            Dim workbook As T = Nothing
            Dim sourceStream As System.IO.MemoryStream = Nothing
            Try
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Select Case inputMode
                    Case "file"
                        workbook = CreateInstance(filePath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Case "bytes"
                        workbook = CreateInstance(System.IO.File.ReadAllBytes(filePath), options)
                    Case "stream"
                        sourceStream = New System.IO.MemoryStream(System.IO.File.ReadAllBytes(filePath))
                        workbook = CreateInstance(sourceStream, options)
                    Case Else
                        Throw New ArgumentOutOfRangeException(NameOf(inputMode))
                End Select
                If useDirectRgb Then
                    ' Equivalent theme-red and direct-red inputs must retain the same captured tints.
                    Dim freeEngine = TryCast(workbook, ExcelOps.EpplusFreeExcelDataOperations)
                    Dim polyformEngine = TryCast(workbook, ExcelOps.EpplusPolyformExcelDataOperations)
                    For row As Integer = 10 To 12
                        If freeEngine IsNot Nothing Then
                            Dim font = freeEngine.Workbook.Worksheets("Accent reference").Cells(row, 2).Style.Font.Color
                            Dim fill = freeEngine.Workbook.Worksheets("Accent reference").Cells(row, 3).Style.Fill.BackgroundColor
                            Dim fontTint = font.Tint
                            Dim fillTint = fill.Tint
                            font.SetColor(System.Drawing.Color.Red)
                            fill.SetColor(System.Drawing.Color.Red)
                            font.Tint = fontTint
                            fill.Tint = fillTint
                        ElseIf polyformEngine IsNot Nothing Then
                            Dim font = polyformEngine.Workbook.Worksheets("Accent reference").Cells(row, 2).Style.Font.Color
                            Dim fill = polyformEngine.Workbook.Worksheets("Accent reference").Cells(row, 3).Style.Fill.BackgroundColor
                            Dim fontTint = font.Tint
                            Dim fillTint = fill.Tint
                            font.SetColor(System.Drawing.Color.Red)
                            fill.SetColor(System.Drawing.Color.Red)
                            font.Tint = fontTint
                            fill.Tint = fillTint
                        End If
                    Next
                End If
                ' Identify the source in review exports without changing the checked-in workbook.
                Dim exportHeader = workbook.LookupCellValue(Of String)("Accent reference", 1, 0, FormulaCalculationMode.EngineDefault) & " - XLSX-Vorlage: " & fileName
                workbook.WriteCellValue(Of String)("Accent reference", 1, 0, exportHeader)
                Dim sheetHtml = workbook.ExportSheetToHtml("Accent reference", New HtmlSheetExportOptions()).ToString()
                Dim workbookHtml = workbook.ExportWorkbookToHtml(New HtmlWorkbookExportOptions()).ToString()
                Dim outputMode = inputMode & If(useDirectRgb, ".rgb", "")
                Dim enginePrefix = If(GetType(T) Is GetType(ExcelOps.EpplusFreeExcelDataOperations), "epplus4",
                                      If(GetType(T) Is GetType(ExcelOps.EpplusPolyformExcelDataOperations), "epplus8", GetType(T).Name))
                System.IO.File.WriteAllText(TestEnvironment.FullPathOfDynTestFile(workbook, enginePrefix & "." & fileName & "." & outputMode & ".sheet.html"), sheetHtml)
                System.IO.File.WriteAllText(TestEnvironment.FullPathOfDynTestFile(workbook, enginePrefix & "." & fileName & "." & outputMode & ".workbook.html"), workbookHtml)
                AssertHtmlThemeReferences(sheetHtml, references, "sheet", workbook.EngineName, exportHeader)
                AssertHtmlThemeReferences(workbookHtml, references, "workbook", workbook.EngineName, exportHeader)
                Using algorithm = System.Security.Cryptography.SHA256.Create(), input = System.IO.File.OpenRead(filePath)
                    Dim actualHash = BitConverter.ToString(algorithm.ComputeHash(input)).Replace("-", "")
                    ClassicAssert.That(actualHash, [Is].EqualTo(references(0)("WorkbookSha256")), "The dynamic export header must not modify the XLSX template.")
                End Using
            Catch ex As NotSupportedException When ex.Message.EndsWith(" does not support ExcelOps HTML export.", StringComparison.Ordinal)
                ClassicAssert.Ignore(ex.Message)
            Finally
                If workbook IsNot Nothing Then workbook.Close()
                If sourceStream IsNot Nothing Then sourceStream.Dispose()
            End Try
        End Sub

        Private Shared Function ReadHtmlThemeReferences(fileName As String) As List(Of Dictionary(Of String, String))
            Dim result As New List(Of Dictionary(Of String, String))()
            Dim csvPath = TestEnvironment.FullPathOfExistingTestFile("test_data", "HtmlExportThemeExcelReferences.csv")
            Using parser As New Microsoft.VisualBasic.FileIO.TextFieldParser(csvPath)
                parser.SetDelimiters(",")
                parser.HasFieldsEnclosedInQuotes = True
                Dim headers = parser.ReadFields()
                While Not parser.EndOfData
                    Dim fields = parser.ReadFields()
                    ClassicAssert.That(fields.Length, [Is].EqualTo(headers.Length), "Invalid Excel reference CSV row.")
                    Dim row As New Dictionary(Of String, String)(StringComparer.Ordinal)
                    For index As Integer = 0 To headers.Length - 1
                        row.Add(headers(index), fields(index))
                    Next
                    If row("Workbook") = fileName Then result.Add(row)
                End While
            End Using
            Return result
        End Function

        Private Shared Sub AssertHtmlThemeReferences(html As String, references As List(Of Dictionary(Of String, String)), exportKind As String, engineName As String, expectedSourceHeader As String)
            ' The fixture table is XML-compatible. Parse cells, never search the entire HTML for a hex string.
            Dim tableStart = html.IndexOf("<table", StringComparison.Ordinal)
            ClassicAssert.That(tableStart, [Is].GreaterThanOrEqualTo(0), "Missing exported table.")
            Dim tableEnd = html.IndexOf("</table>", tableStart, StringComparison.Ordinal)
            ClassicAssert.That(tableEnd, [Is].GreaterThan(tableStart), "Incomplete exported table.")
            Dim table = System.Xml.Linq.XElement.Parse(html.Substring(tableStart, tableEnd + "</table>".Length - tableStart))
            Dim cells = table.Descendants().Where(Function(element) element.Name.LocalName = "td" OrElse element.Name.LocalName = "th").ToList()
            Using assertions = Assert.EnterMultipleScope()
                ClassicAssert.That(cells.Where(Function(cell) cell.Value = expectedSourceHeader).Count(), [Is].EqualTo(1), engineName & " / " & exportKind & ": A2 must identify the XLSX template.")
                For Each reference In references
                    Dim context = engineName & " / " & exportKind & " / " & reference("Workbook") & " / " & reference("Sheet") & "!" & reference("Address") & " / " & reference("CaseId")
                    Dim matches = cells.Where(Function(cell) cell.Value = reference("Text")).ToList()
                    ClassicAssert.That(matches.Count, [Is].EqualTo(1), context & ": expected exactly one matching cell.")
                    If matches.Count <> 1 Then Continue For
                    Dim styles As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
                    Dim styleAttribute = matches(0).Attribute("style")
                    If styleAttribute IsNot Nothing Then
                        For Each declaration In styleAttribute.Value.Split(";"c)
                            Dim colon = declaration.IndexOf(":"c)
                            If colon >= 0 Then styles(declaration.Substring(0, colon).Trim()) = declaration.Substring(colon + 1).Trim()
                        Next
                    End If
                    Dim fontColor As String = ""
                    Dim fillColor As String = ""
                    styles.TryGetValue("color", fontColor)
                    styles.TryGetValue("background-color", fillColor)
                    ClassicAssert.That(If(fontColor, "").ToUpperInvariant(), [Is].EqualTo(reference("FontRgb")), context & ": font color.")
                    ClassicAssert.That(If(fillColor, "").ToUpperInvariant(), [Is].EqualTo(reference("FillRgb")), context & ": fill color (empty means no fill).")
                Next
            End Using
        End Sub

        <Test>
        Public Sub HtmlExportWorkbookGrunddaten01()
            Dim TestXlsxFile = TestFiles.TestFileGrund01()
            System.Console.WriteLine("TEST IN FILE: " & TestXlsxFile.FullName)

            Try
                Dim Wb As CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestXlsxFile.FullName, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                Dim TestHtmlOutputFile = TestEnvironment.FullPathOfDynTestFile(Wb, TestXlsxFile.Name & ".html")
                System.Console.WriteLine("TEST OUT FILE: " & TestHtmlOutputFile)
                Wb.ExportWorkbookToHtml(TestHtmlOutputFile, New HtmlWorkbookExportOptions() With {.SheetNavigationActionStyle = HtmlWorkbookExportOptions.SheetNavigationActionStyles.JumpToAnchor})
                HtmlVisualReview.OpenIfRequested(TestHtmlOutputFile, openByDefault:=True)
            Catch ex As NotSupportedException When ex.Message.EndsWith(" does not support ExcelOps HTML export.", StringComparison.Ordinal)
                ClassicAssert.Ignore(ex.Message)
            Catch ex As TypeInitializationException
                ClassicAssert.Ignore("Not supported on this platform " & System.Environment.OSVersion.Platform.ToString)
            End Try

        End Sub

        <Test>
        Public Sub HtmlExportWorkbookHtmlExport01()
            Dim TestXlsxFile = TestFiles.TestFileHtmlExport01()
            System.Console.WriteLine("TEST IN FILE: " & TestXlsxFile.FullName)

            Try
                With Nothing
                    Dim Wb As CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestXlsxFile.FullName, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                    Dim TestHtmlOutputFile = TestEnvironment.FullPathOfDynTestFile(Wb, TestXlsxFile.Name & ".nav-anchor.html")
                    System.Console.WriteLine("TEST OUT FILE: " & TestHtmlOutputFile)
                    Wb.ExportWorkbookToHtml(TestHtmlOutputFile, New HtmlWorkbookExportOptions() With {.SheetNavigationActionStyle = HtmlWorkbookExportOptions.SheetNavigationActionStyles.JumpToAnchor})
                    HtmlVisualReview.OpenIfRequested(TestHtmlOutputFile, openByDefault:=True)
                End With
                With Nothing
                    Dim Wb As CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestXlsxFile.FullName, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                    Dim TestHtmlOutputFile = TestEnvironment.FullPathOfDynTestFile(Wb, TestXlsxFile.Name & ".nav-anchor-fixed-on-top.html")
                    System.Console.WriteLine("TEST OUT FILE: " & TestHtmlOutputFile)
                    Wb.ExportWorkbookToHtml(TestHtmlOutputFile, New HtmlWorkbookExportOptions() With {.SheetNavigationActionStyle = HtmlWorkbookExportOptions.SheetNavigationActionStyles.JumpToAnchor, .SheetNavigationAlwaysVisible = True})
                    HtmlVisualReview.OpenIfRequested(TestHtmlOutputFile, openByDefault:=True)
                End With
                With Nothing
                    Dim Wb As CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase = Me.CreateInstance(TestXlsxFile.FullName, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                    Dim TestHtmlOutputFile = TestEnvironment.FullPathOfDynTestFile(Wb, TestXlsxFile.Name & ".nav-switch.html")
                    System.Console.WriteLine("TEST OUT FILE: " & TestHtmlOutputFile)
                    Wb.ExportWorkbookToHtml(TestHtmlOutputFile, New HtmlWorkbookExportOptions() With {.SheetNavigationActionStyle = HtmlWorkbookExportOptions.SheetNavigationActionStyles.SwitchVisibleSheet})
                    HtmlVisualReview.OpenIfRequested(TestHtmlOutputFile, openByDefault:=True)
                End With
            Catch ex As NotSupportedException When ex.Message.EndsWith(" does not support ExcelOps HTML export.", StringComparison.Ordinal)
                ClassicAssert.Ignore(ex.Message)
            Catch ex As TypeInitializationException
                ClassicAssert.Ignore("Not supported on this platform " & System.Environment.OSVersion.Platform.ToString)
            End Try

        End Sub

        <Test>
        Public Sub HtmlExportWorksheetGrunddatenV19()
            Dim TestXlsxFile = TestFiles.TestFileGrund01()
            System.Console.WriteLine("TEST IN FILE: " & TestXlsxFile.FullName)

            Dim TempFilePng As String = TestEnvironment.FullPathOfDynTestFile(Me.CreateInstanceUninitialized, "excel_test_chart.png")
            Dim Workbook = PrepareAndFillExcelFileWithChart(0)

            Dim Wb As CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase = Nothing
            Try
                Wb = Me.CreateInstance(TestXlsxFile.FullName, ExcelOps.ExcelDataOperationsBase.OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Catch ex As TypeInitializationException
                ClassicAssert.Ignore("Not supported on this platform " & System.Environment.OSVersion.Platform.ToString)
            End Try
            For Each WorkSheetName In Wb.WorkSheetNames
                System.Console.WriteLine("FOUND WORKSHEET: " & WorkSheetName)
            Next
            Try
                For Each WorkSheetName In Wb.WorkSheetNames
                    With Nothing
                        Dim TestHtmlOutputFile = TestEnvironment.FullPathOfDynTestFile(Me.CreateInstanceUninitialized, TestXlsxFile.Name & "." & WorkSheetName & ".no-title.html")
                        System.Console.WriteLine("TEST OUT FILE: " & TestHtmlOutputFile)
                        Wb.ExportSheetToHtml(WorkSheetName, TestHtmlOutputFile, New HtmlSheetExportOptions)
                        HtmlVisualReview.OpenIfRequested(TestHtmlOutputFile, openByDefault:=True)
                    End With
                    With Nothing
                        Dim TestHtmlOutputFile = TestEnvironment.FullPathOfDynTestFile(Me.CreateInstanceUninitialized, TestXlsxFile.Name & "." & WorkSheetName & ".h2.html")
                        Wb.ExportSheetToHtml(WorkSheetName, TestHtmlOutputFile, New HtmlSheetExportOptions() With {.ExportSheetNameAsTitle = HtmlSheetExportOptions.SheetTitleStyles.H2})
                        HtmlVisualReview.OpenIfRequested(TestHtmlOutputFile, openByDefault:=True)
                    End With
                Next
            Catch ex As NotSupportedException When ex.Message.EndsWith(" does not support ExcelOps HTML export.", StringComparison.Ordinal)
                ClassicAssert.Ignore(ex.Message)
            End Try

        End Sub
#End Region

    End Class

End Namespace
