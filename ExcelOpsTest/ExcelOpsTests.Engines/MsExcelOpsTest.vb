Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports NUnit.Framework.Legacy

Namespace ExcelOpsTests.Engines

    <NonParallelizable>
    Partial Public Class MsExcelOpsTest
        Inherits ExcelOpsTestBase(Of ExcelOps.MsExcelDataOperations)

        <TestCase(".xls")>
        <TestCase(".xlsb")>
        <TestCase(".xlt")>
        <TestCase(".ods")>
        Public Sub LegacyWorkbookFormatsUseNativeExcelFormat(extension As String)
            VerifyLegacyWorkbookFormat(extension)
        End Sub

        <Test>
        Public Sub EncryptedTemplateWithVbaUsesDestinationFormat()
            WorkbookFormatCases.EncryptedTemplateRoundTrip(
                Function(path, options) CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options), ".xltm", hasVba:=True)
        End Sub

        Public Overrides ReadOnly Property ExpectedEngineName As String = "Microsoft Excel (2013 or higher)"

        Protected Overrides Function _CreateInstance(file As String, mode As ExcelOps.ExcelDataOperationsBase.OpenMode, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.MsExcelDataOperations
            If MsExcelInstance Is Nothing OrElse MsExcelInstance.IsClosed OrElse MsExcelInstance.IsDisposed Then
                'recreate excel instance
                MsExcelInstance = New CompuMaster.Excel.MsExcelCom.MsExcelApplicationWrapper
            ElseIf AlwaysCloseAllWorkbooksInNewEngineInstances Then
                MsExcelInstance.Workbooks.CloseAllWorkbooks()
            End If
            Return New ExcelOps.MsExcelDataOperations(file, mode, MsExcelInstance, False, options)
        End Function

        Protected Overrides Function _CreateInstanceUninitialized() As ExcelOps.MsExcelDataOperations
            If MsExcelInstance Is Nothing OrElse MsExcelInstance.IsClosed OrElse MsExcelInstance.IsDisposed Then
                'recreate excel instance
                MsExcelInstance = New CompuMaster.Excel.MsExcelCom.MsExcelApplicationWrapper
            ElseIf AlwaysCloseAllWorkbooksInNewEngineInstances Then
                MsExcelInstance.Workbooks.CloseAllWorkbooks()
            End If
            Return New ExcelOps.MsExcelDataOperations(ExcelDataOperationsBase.OpenMode.Uninitialized)
        End Function

        <OneTimeSetUp>
        Public Sub OneTimeSetup()
        End Sub

        <SetUp>
        Public Sub Setup()
            AlwaysCloseAllWorkbooksInNewEngineInstances = True
        End Sub

        <TearDown>
        Public Sub TearDown()
            If MsExcelInstance Is Nothing Then Return
            Dim WbCount As Integer = MsExcelInstance.Workbooks.Count
            Dim AssertionMessageWbCount As String = Nothing
            For MyCounter As Integer = 0 To WbCount - 1
                If AssertionMessageWbCount <> Nothing Then AssertionMessageWbCount &= ","
                AssertionMessageWbCount &= MsExcelInstance.Workbooks.Workbook(MyCounter + 1).Name
            Next
            If AlwaysCloseAllWorkbooksInNewEngineInstances = False Then
                For MyCounter As Integer = WbCount To 2 Step -1
                    MsExcelInstance.Workbooks.Workbook(MyCounter).CloseAndDispose()
                Next
            End If
            ClassicAssert.LessOrEqual(WbCount, 1, AssertionMessageWbCount)
            If WbCount = 1 Then
                MsExcelInstance.Workbooks.Workbook(1).CloseAndDispose()
            End If
        End Sub

        <OneTimeTearDown>
        Public Sub OneTimeTearDown()
            If MsExcelInstance Is Nothing Then Return
            MsExcelInstance.Workbooks.CloseAllWorkbooks()
            MsExcelInstance.Close()
            MsExcelInstance.Dispose()
            CompuMaster.ComInterop.ComTools.GarbageCollectAndWaitForPendingFinalizers()
        End Sub

        ''' <summary>
        ''' Allows multiple worksheets since 2nd CreateInstance method call doesn't close previously opened workbook(s)
        ''' </summary>
        ''' <returns></returns>
        Protected Property AlwaysCloseAllWorkbooksInNewEngineInstances As Boolean = True

        ''' <summary>
        ''' Configures the environment to allow multiple workbooks in MS Excel (otherwise all workbook would get closed in test setup)
        ''' </summary>
        Protected Sub ClosedAllWorkbooksAndAllowMultipleWorkbooksForThisTestRun()
            MsExcelInstance.Workbooks.CloseAllWorkbooks()
            AlwaysCloseAllWorkbooksInNewEngineInstances = False
        End Sub

        Private MsExcelInstance As CompuMaster.Excel.MsExcelCom.MsExcelApplicationWrapper

        <TestCase(True)>
        <TestCase(False)>
        Public Sub WorkbookReferences_ExcelTracksSourceEditsOnlyInAnOpenDestination(destinationOpen As Boolean)
            Dim directory = IO.Path.Combine(IO.Path.GetTempPath(), "ExcelOps-WorkbookLinks-" & Guid.NewGuid().ToString("N"))
            IO.Directory.CreateDirectory(directory)
            Dim source As MsExcelDataOperations = Nothing
            Dim target As MsExcelDataOperations = Nothing
            Try
                WorkbookReferenceCoverage.CopyPair(directory)
                AlwaysCloseAllWorkbooksInNewEngineInstances = False
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
                source = Me.CreateInstance(IO.Path.Combine(directory, WorkbookReferenceCoverage.SourceName), ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Dim targetPath = IO.Path.Combine(directory, WorkbookReferenceCoverage.TargetName)
                If destinationOpen Then target = Me.CreateInstance(targetPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)

                source.AddRow(WorkbookReferenceCoverage.RemoteSheet, 1, 1, True)
                source.Save()

                If Not destinationOpen Then target = Me.CreateInstance(targetPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Dim expectedAddress = If(destinationOpen, "$B$3", "$B$2")
                Dim expectedSuffix = WorkbookReferenceCoverage.RemoteSheet & "'!" & expectedAddress
                Assert.That(target.LookupCellFormula(WorkbookReferenceCoverage.ChecksSheet, 0, 0), Does.EndWith(expectedSuffix))
            Finally
                If target IsNot Nothing AndAlso Not target.IsClosed Then target.Close()
                If source IsNot Nothing AndAlso Not source.IsClosed Then source.Close()
                IO.Directory.Delete(directory, True)
            End Try
        End Sub

        <Test>
        Public Sub PasswordEncryptionRoundTripsBetweenExcelAndOpenXml()
            Dim directory = IO.Path.Combine(IO.Path.GetTempPath(), "ExcelOps-Encryption-" & Guid.NewGuid().ToString("N"))
            IO.Directory.CreateDirectory(directory)
            Dim source = IO.Path.Combine(directory, "Excel.xlsx")
            Dim edited = IO.Path.Combine(directory, "OpenXml.xlsx")
            Const noReset = ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
                .PasswordForOpening = "test-in-68",
                .DisableInitialCalculation = True
            }
            Dim excel As MsExcelDataOperations = Nothing
            Try
                excel = CreateInstance(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile, options)
                Dim sheetName = excel.WorkSheetNames().Single()
                excel.WriteCellValue(sheetName, 0, 0, 42)
                excel.SaveAs(source, noReset)
                excel.Close()
                Using workbook As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Assert.That(workbook.FileEncryptionEnabled, [Is].True)
                    Assert.That(workbook.LookupCellValue(Of Integer)(sheetName, 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42))
                    workbook.WriteCellValue(sheetName, 0, 0, 57)
                    workbook.SetFileEncryptionPassword("test-out-68")
                    workbook.SaveAs(edited, noReset)
                End Using
                options.PasswordForOpening = "test-out-68"
                excel = CreateInstance(edited, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Assert.That(excel.LookupCellValue(Of Integer)(sheetName, 0, 0, FormulaCalculationMode.EngineDefault), [Is].EqualTo(57))
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                IO.Directory.Delete(directory, recursive:=True)
            End Try
        End Sub

        <Test>
        Public Sub WorkbookReferences_ExcelReopensAndCalculatesOpenXmlOutput()
            Dim directory = IO.Path.Combine(IO.Path.GetTempPath(), "ExcelOps-WorkbookLinks-" & Guid.NewGuid().ToString("N"))
            IO.Directory.CreateDirectory(directory)
            Dim target As MsExcelDataOperations = Nothing
            Try
                WorkbookReferenceCoverage.CopyPair(directory)
                Dim original = IO.Path.Combine(directory, WorkbookReferenceCoverage.TargetName)
                Dim edited = IO.Path.Combine(directory, "edited.xlsx")
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Using editor As New OpenXmlExcelDataOperations(original, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    WorkbookReferenceCoverage.EditTarget(editor)
                    editor.SaveCopyAs(edited, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using

                target = Me.CreateInstance(edited, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                target.RecalculateAll()
                Assert.That(target.LookupCellValue(Of Integer)(WorkbookReferenceCoverage.ChecksSheet, 2, 0, FormulaCalculationMode.EngineDefault),
                            [Is].EqualTo(36))
            Finally
                If target IsNot Nothing AndAlso Not target.IsClosed Then target.Close()
                IO.Directory.Delete(directory, True)
            End Try
        End Sub

        <Test>
        Public Sub ExcelRejectsRemovingItsLastWorksheetAndReopensTheSavedPlaceholder()
            Dim output = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True
            }
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), ExcelDataOperationsBase.OpenMode.CreateFile, options)
                    workbook.RemoveSheet(workbook.SheetNames().Single())
                    workbook.SaveAs(output, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Dim sheet = excel.WorkSheetNames().Single()
                Assert.That(sheet, [Is].EqualTo("Sheet1"))
                Dim application = excel.Workbook.Application
                Dim alerts = application.DisplayAlerts
                Try
                    application.DisplayAlerts = False
                    Dim failure = Assert.Throws(Of System.Runtime.InteropServices.COMException)(Sub() excel.RemoveSheet(sheet))
                    Assert.That(failure.HResult, [Is].EqualTo(&H800A03EC))
                Finally
                    application.DisplayAlerts = alerts
                End Try
                Assert.That(excel.IsClosed, [Is].False)
                Assert.That(excel.SheetNames(), [Is].EqualTo({sheet}))
            Catch ex As PlatformNotSupportedException
                Assert.Ignore(ex.Message)
            Catch ex As CompuMaster.ComInterop.ComApplicationNotAvailableException
                Assert.Ignore(ex.Message)
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                If IO.File.Exists(output) Then IO.File.Delete(output)
            End Try
        End Sub


        <Test>
        Public Sub ExcelReopensAndCalculatesOpenXmlAuthoredDynamicArrays()
            Dim output = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableCalculationEngine = False
            }
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Dim name As String
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), ExcelDataOperationsBase.OpenMode.CreateFile, options)
                    name = workbook.SheetNames()(0)
                    workbook.AutoCalculationEnabledWorkbookSetting = False
                    workbook.WriteDynamicArrayFormula(name, 1, 1, "SEQUENCE(3,2,10,2)", True)
                    workbook.WriteDynamicArrayFormula(name, 1, 4, "TRANSPOSE(B2#)", False)
                    workbook.WriteCellValue(name, 2, 11, 123.0)
                    workbook.WriteDynamicArrayFormula(name, 1, 11, "SEQUENCE(2)", True)
                    workbook.WriteDynamicArrayFormula(name, 1, 13, "MAP({1;2},LAMBDA(item,item+3))", False)
                    workbook.WriteDynamicArrayFormula(name, 1, 15, "BYROW({1,2;3,4},SUM)", False)
                    workbook.WriteDynamicArrayFormula(name, 1, 17, "LET(SIN,3,LAMBDA(item,SIN(item)+SIN)(0))", False)
                    workbook.WriteDynamicArrayFormula(name, 1, 19, "LET(fn,LAMBDA(item,item*2),fn(3))", False)
                    workbook.WriteDynamicArrayFormula(name, 1, 21, "AGGREGATE(14,4,B2:B4,{1;2})", False)
                    workbook.SaveCopyAs(output, recalculateWorkbook:=False, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using

                excel = CreateInstance(output, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Assert.That(excel.LookupCellValue(Of Double)(name, 3, 2, FormulaCalculationMode.EngineDefault), [Is].EqualTo(20.0))
                excel.RecalculateAll()
                Assert.That(excel.LookupCellValue(Of Double)(name, 2, 6, FormulaCalculationMode.EngineDefault), [Is].EqualTo(20.0))
                Assert.That(ReadFormulaReferenceResult(excel, New ExcelCell(name, "L2", ExcelCell.ValueTypes.All)), [Is].EqualTo("#SPILL!"))
                Assert.That(excel.LookupCellValue(Of Double)(name, 2, 11, FormulaCalculationMode.EngineDefault), [Is].EqualTo(123.0))
                Assert.That(excel.LookupCellValue(Of Double)(name, 2, 13, FormulaCalculationMode.EngineDefault), [Is].EqualTo(5.0))
                Assert.That(excel.LookupCellValue(Of Double)(name, 2, 15, FormulaCalculationMode.EngineDefault), [Is].EqualTo(7.0))
                Assert.That(excel.LookupCellValue(Of Double)(name, 1, 17, FormulaCalculationMode.EngineDefault), [Is].EqualTo(3.0))
                Assert.That(excel.LookupCellValue(Of Double)(name, 1, 19, FormulaCalculationMode.EngineDefault), [Is].EqualTo(6.0))
                Assert.That(excel.LookupCellValue(Of Double)(name, 2, 21, FormulaCalculationMode.EngineDefault), [Is].EqualTo(14.0))
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                IO.File.Delete(output)
            End Try
        End Sub

        <Test, Explicit("Known2Fail But Less Important")> Public Sub ManualRunOnly_KillAllMsExcelAppProcesses()
            Dim MsExcelProcessesBefore As System.Diagnostics.Process() = System.Diagnostics.Process.GetProcessesByName("EXCEL")
            Console.WriteLine("Found " & MsExcelProcessesBefore.Length & " EXCEL processes")
            ExcelOps.MsExcelDataOperations.CheckForRunningMsExcelInstancesAndAskUserToKill()
            ClassicAssert.Pass()
        End Sub

        <Test> Public Overrides Sub CopySheetContent()
            Me.ClosedAllWorkbooksAndAllowMultipleWorkbooksForThisTestRun()
            MyBase.CopySheetContent()
        End Sub

        Protected Overrides Sub TestInCultureContext_AssignCurrentThreadCulture()
            MsExcelInstance.SetCultureContext(System.Threading.Thread.CurrentThread.CurrentCulture)
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Function ReadFormulaReferenceResult(workbook As ExcelDataOperationsBase, address As ExcelCell) As Object
            ' Read native values after worksheet calculation, including empty text and typed Excel errors.
            Dim native = DirectCast(workbook, MsExcelDataOperations).Workbook
            Dim sheet = DirectCast(native.Worksheets.Item(address.SheetName), Microsoft.Office.Interop.Excel.Worksheet)
            Dim cell = sheet.Range(address.Address)
            Try
                Dim value As Object = cell.Value2
                If value Is Nothing OrElse (TypeOf value Is String AndAlso DirectCast(value, String).Length = 0) Then
                    ' Excel may leave an unloaded dynamic array anchor clean after the worksheet pass.
                    cell.Dirty()
                    cell.Calculate()
                    value = cell.Value2
                End If
                If Not TypeOf value Is Integer Then Return value
                Select Case DirectCast(value, Integer) And &HFFFF
                    Case 2045 : Return "#SPILL!"
                    Case 2050 : Return "#CALC!"
                End Select
                Return workbook.LookupCellErrorValue(address.SheetName, address.RowIndex, address.ColumnIndex)
            Finally
                Runtime.InteropServices.Marshal.ReleaseComObject(cell)
                Runtime.InteropServices.Marshal.ReleaseComObject(sheet)
            End Try
        End Function

        Protected Overrides Function _CreateInstance(data() As Byte, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.MsExcelDataOperations
            Throw New NotSupportedException
        End Function

        Protected Overrides Function _CreateInstance(data As IO.Stream, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.MsExcelDataOperations
            Throw New NotSupportedException
        End Function
    End Class

End Namespace
