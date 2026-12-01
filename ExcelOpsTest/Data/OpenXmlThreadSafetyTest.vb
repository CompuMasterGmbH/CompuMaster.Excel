Imports System.IO
Imports System.Threading
Imports System.Threading.Tasks
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports NUnit.Framework

<TestFixture>
Public Class OpenXmlThreadSafetyTest
    Private Shared ReadOnly Deadline As TimeSpan = TimeSpan.FromSeconds(10)
    Private Const Sheet As String = "Sheet1"

    <Test>
    Public Sub CachedRangeObservesOneCommittedAutomaticCalculation()
        Dim session As New ExcelFormulaSession()
        Using entered As New ManualResetEventSlim(), release As New ManualResetEventSlim(),
              book = CreateBook(session, "Book", automatic:=True)
            session.RegisterFunction("APP.DOUBLE",
                Function(context, args)
                    Dim input = CDbl(args(0).Value)
                    If input = 2.0 Then
                        entered.Set()
                        WaitForSignal(release)
                    End If
                    Return ExcelFormulaValue.FromNumber(input * 2)
                End Function)

            book.WriteCellFormula(Sheet, 0, 1, "APP.DOUBLE(A1)", False)
            book.WriteCellValue(Sheet, 0, 0, 1.0)
            Dim range As New ExcelRange(Sheet, "A1:B1")
            Assert.That(book.LookupCellValue(Of Double)(range, FormulaCalculationMode.UseCachedValueOnly),
                        [Is].EqualTo({1.0, 2.0}))

            Dim writer = Task.Run(Sub() book.WriteCellValue(Sheet, 0, 0, 2.0))
            Dim reader As Task(Of List(Of Double)) = Nothing
            Try
                WaitForSignal(entered)
                Dim readerThread As Thread = Nothing
                reader = StartWorker(Function() book.LookupCellValue(Of Double)(range, FormulaCalculationMode.UseCachedValueOnly),
                                     readerThread)
                Assert.That(SpinWait.SpinUntil(Function() reader.IsCompleted OrElse IsWaiting(readerThread), Deadline), [Is].True)
            Finally
                release.Set()
            End Try

            Finish(writer)
            Dim observed = Finish(reader)
            Assert.That(observed(1), [Is].EqualTo(2 * observed(0)), "The input and its cached formula came from different edits.")
            Assert.That(book.LookupCellValue(Of Double)(range, FormulaCalculationMode.UseCachedValueOnly),
                        [Is].EqualTo({2.0, 4.0}))
        End Using
    End Sub

    <Test>
    Public Sub ParallelMissingCacheReadsInvokeTheCallbackOnce()
        Dim session As New ExcelFormulaSession()
        Dim calls = 0
        Using entered As New ManualResetEventSlim(), release As New ManualResetEventSlim(),
              book = CreateBook(session, "Book")
            session.RegisterFunction("APP.PROBE",
                Function(context, args)
                    If Interlocked.Increment(calls) = 1 Then
                        entered.Set()
                        WaitForSignal(release)
                    End If
                    Return ExcelFormulaValue.FromNumber(42)
                End Function)

            book.WriteCellFormula(Sheet, 0, 0, "APP.PROBE()", False)
            Dim read As Func(Of Double) = Function() book.LookupCellValue(Of Double)(Sheet, 0, 0, FormulaCalculationMode.CalculateIfMissing)
            Dim first = Task.Run(read)
            Dim second As Task(Of Double) = Nothing
            Try
                WaitForSignal(entered)
                Dim secondThread As Thread = Nothing
                second = StartWorker(read, secondThread)
                Assert.That(SpinWait.SpinUntil(Function() IsWaiting(secondThread), Deadline), [Is].True)
            Finally
                release.Set()
            End Try

            Assert.That(Finish(first), [Is].EqualTo(42.0))
            Assert.That(Finish(second), [Is].EqualTo(42.0))
            Assert.That(calls, [Is].EqualTo(1))
        End Using
    End Sub

    <Test>
    Public Sub CallbackWorkbookContextRejectsReadsOnAnotherThreadWhileStillActive()
        Dim session As New ExcelFormulaSession()
        Using book = CreateBook(session, "Book")
            book.WriteCellValue(Sheet, 1, 0, 8.0)
            session.RegisterFunction("APP.CONTEXT",
                Function(context, args)
                    Dim workerThread As Thread = Nothing
                    Dim worker = StartWorker(
                        Function()
                            Try
                                context.Workbook.ReadCell(Address("A2"))
                                Return False
                            Catch ex As InvalidOperationException
                                Return True
                            End Try
                        End Function, workerThread)
                    Dim rejected = Finish(worker)
                    Dim ownRead = CDbl(context.Workbook.ReadCell(Address("A2")).Value)
                    Return ExcelFormulaValue.FromNumber(If(rejected, ownRead, -1))
                End Function)
            book.WriteCellFormula(Sheet, 0, 0, "APP.CONTEXT()", False)
            book.RecalculateCell(Address("A1"))
            Assert.That(Cached(book, 0), [Is].EqualTo(8.0))
        End Using
    End Sub

    <Test>
    Public Sub CallbackCannotReenterStructuralEditing()
        Dim session As New ExcelFormulaSession()
        Using book = CreateBook(session, "Book")
            book.AddSheet("Other")
            session.RegisterFunction("APP.REENTER",
                Function(context, args)
                    Try
                        book.RenameWorksheet("Other", "Renamed", True)
                        Return ExcelFormulaValue.FromNumber(-1)
                    Catch ex As InvalidOperationException
                        Return ExcelFormulaValue.FromNumber(1)
                    End Try
                End Function)
            book.WriteCellFormula(Sheet, 0, 0, "APP.REENTER()", False)
            book.RecalculateCell(Address("A1"))
            Assert.That(book.SheetNames(), [Is].EqualTo({Sheet, "Other"}))
            Assert.That(Cached(book, 0), [Is].EqualTo(1.0))
        End Using
    End Sub

    <Test>
    Public Sub ParallelTransfersAppendAtTwoDifferentPositions()
        Using sourceA = CreateBook(), sourceB = CreateBook(), destination = CreateBook()
            sourceA.AddSheet("Alpha")
            sourceB.AddSheet("Beta")
            ' Warm the workbook roots so this test isolates append position rather than SDK lazy loading.
            Assert.That(destination.SheetNames(), [Is].EqualTo({Sheet}))
            Assert.That(sourceA.SheetNames(), Does.Contain("Alpha"))
            Assert.That(sourceB.SheetNames(), Does.Contain("Beta"))
            Dim first As Task(Of SheetTransferResult) = Nothing
            Dim second As Task(Of SheetTransferResult) = Nothing

            ' Park both callers at the existing structural gate to expose validation outside that gate.
            SyncLock OpenXmlExcelDataOperations.WorkbookSessionLock
                Dim firstThread As Thread = Nothing, secondThread As Thread = Nothing
                first = StartWorker(Function() sourceA.CopySheet("Alpha", destination), firstThread)
                second = StartWorker(Function() sourceB.CopySheet("Beta", destination), secondThread)
                Assert.That(SpinWait.SpinUntil(Function() IsWaiting(firstThread) AndAlso IsWaiting(secondThread), Deadline), [Is].True)
            End SyncLock

            Dim a = Finish(first)
            Dim b = Finish(second)
            Dim names = destination.SheetNames()
            Assert.That({a.TargetSheetIndex, b.TargetSheetIndex}, [Is].EquivalentTo({1, 2}))
            Assert.That(names(a.TargetSheetIndex), [Is].EqualTo("Alpha"))
            Assert.That(names(b.TargetSheetIndex), [Is].EqualTo("Beta"))
        End Using
    End Sub

    <Test>
    Public Sub SequentialTransfersWithTheSameFixturesAreSupported()
        Using first = CreateBook(), second = CreateBook()
            first.AddSheet("Alpha")
            second.AddSheet("Beta")
            Assert.That(first.CopySheet("Alpha", second).TargetSheetIndex, [Is].EqualTo(2))
            Assert.That(second.CopySheet("Beta", first).TargetSheetIndex, [Is].EqualTo(2))
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub OppositeTransfersCompleteAcrossDistinctOrSharedCalculationGates(sharedCalculationGate As Boolean)
        Dim session As ExcelFormulaSession = If(sharedCalculationGate, New ExcelFormulaSession(), Nothing)
        Using ready As New Barrier(2), first = CreateBook(session, "First"), second = CreateBook(session, "Second")
            first.AddSheet("Alpha")
            second.AddSheet("Beta")
            Dim unused As Thread = Nothing
            Dim intoSecond = StartWorker(
                Function()
                    If Not ready.SignalAndWait(Deadline) Then Throw New TimeoutException()
                    Return first.CopySheet("Alpha", second)
                End Function, unused)
            Dim intoFirst = StartWorker(
                Function()
                    If Not ready.SignalAndWait(Deadline) Then Throw New TimeoutException()
                    Return second.CopySheet("Beta", first)
                End Function, unused)
            Assert.That(Finish(intoSecond).TargetSheetName, [Is].EqualTo("Alpha"))
            Assert.That(Finish(intoFirst).TargetSheetName, [Is].EqualTo("Beta"))
            Assert.That(first.SheetNames(), Does.Contain("Beta"))
            Assert.That(second.SheetNames(), Does.Contain("Alpha"))
        End Using
    End Sub

    <Test>
    Public Sub ParallelEditsPublishCrossWorkbookDependencies()
        Dim session As New ExcelFormulaSession()
        session.RegisterFunction("APP.SOURCE",
            Function(context, args) context.WorkbookSession.FindWorkbook("Source").ReadCell(Address("A1")))
        Using ready As New Barrier(2), source = CreateBook(session, "Source", automatic:=True),
              target = CreateBook(session, "Target", automatic:=True)
            source.WriteCellValue(Sheet, 0, 0, 0)
            target.WriteCellFormula(Sheet, 0, 1, "APP.SOURCE()+A1", False)
            Dim unused As Thread = Nothing
            Dim writer = StartWorker(Function() WriteSeries(source, ready, 100), unused)
            Dim otherWriter = StartWorker(Function() WriteSeries(target, ready, 200), unused)
            Finish(writer)
            Finish(otherWriter)
            Assert.That(Cached(target, 1), [Is].EqualTo(300.0))
        End Using
    End Sub

    <Test>
    Public Sub CloneAndSaveCopyWhileEditingPreserveCoherentValues()
        Dim path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using ready As New Barrier(2), book = CreateBook(automatic:=True)
                book.WriteCellFormula(Sheet, 0, 1, "2*A1", False)
                book.WriteCellValue(Sheet, 0, 0, 1)
                Dim unused As Thread = Nothing
                Dim writer = StartWorker(Function() WriteSeries(book, ready, 75), unused)
                For index = 1 To 5
                    If index = 1 AndAlso Not ready.SignalAndWait(Deadline) Then Throw New TimeoutException()
                    Using snapshot = book.Clone()
                        Assert.That(Cached(snapshot, 1), [Is].EqualTo(2 * Cached(snapshot, 0)))
                    End Using
                    book.SaveCopyAs(path, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
                    Using reopened As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, OptionsFor())
                        Assert.That(Cached(reopened, 1), [Is].EqualTo(2 * Cached(reopened, 0)))
                    End Using
                Next
                Finish(writer)
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <Test>
    Public Sub ConcurrentCloseAndReloadReportOnlyDefinedWorkbookStates()
        Dim path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using ready As New Barrier(2), book = CreateBook()
                book.WriteCellValue(Sheet, 0, 0, 11.0)
                book.SaveAs(path, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
                Dim unused As Thread = Nothing
                Dim lifecycle = StartWorker(
                    Function()
                        If Not ready.SignalAndWait(Deadline) Then Throw New TimeoutException()
                        For index = 1 To 50
                            book.Close()
                            book.ReloadFromFile()
                        Next
                        Return True
                    End Function, unused)
                If Not ready.SignalAndWait(Deadline) Then Throw New TimeoutException()
                Dim timer = System.Diagnostics.Stopwatch.StartNew()
                Do
                    Try
                        Assert.That(Cached(book, 0), [Is].EqualTo(11.0))
                    Catch ex As InvalidOperationException When ex.Message = "No workbook is open."
                        ' A read can start between the separate Close and ReloadFromFile calls.
                    End Try
                Loop Until lifecycle.IsCompleted OrElse timer.Elapsed >= Deadline
                Finish(lifecycle)
                Assert.That(Cached(book, 0), [Is].EqualTo(11.0))
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <Test>
    Public Sub CallbackRejectsReentryWhileStructuralEditWaitsForCalculation()
        Dim session As New ExcelFormulaSession()
        Using entered As New ManualResetEventSlim(), probe As New ManualResetEventSlim(),
              book = CreateBook(session, "Book")
            book.AddSheet("Other")
            Dim rejected = False
            session.RegisterFunction("APP.LOCK",
                Function(context, args)
                    entered.Set()
                    WaitForSignal(probe)
                    Try
                        book.RenameWorksheet("Other", "Unexpected", True)
                    Catch ex As InvalidOperationException When ex.Message.Contains("workbook callback")
                        rejected = True
                    End Try
                    Return ExcelFormulaValue.FromNumber(1)
                End Function)
            book.WriteCellFormula(Sheet, 0, 0, "APP.LOCK()", False)

            Dim calculation = Task.Run(Sub() book.RecalculateCell(Address("A1")))
            Dim edit As Task(Of Boolean) = Nothing
            Dim gate = OpenXmlExcelDataOperations.WorkbookSessionLock
            Try
                WaitForSignal(entered)
                Dim editThread As Thread = Nothing
                edit = StartWorker(
                    Function()
                        book.RenameWorksheet("Other", "Renamed", True)
                        Return True
                    End Function, editThread)
                Assert.That(SpinWait.SpinUntil(
                    Function()
                        If Monitor.TryEnter(gate) Then
                            Monitor.Exit(gate)
                            Return False
                        End If
                        Return IsWaiting(editThread)
                    End Function, Deadline), [Is].True)
            Finally
                probe.Set()
            End Try

            Finish(calculation)
            Finish(edit)
            Assert.That(rejected, [Is].True)
            Assert.That(book.SheetNames(), [Is].EqualTo({Sheet, "Renamed"}))
        End Using
    End Sub

    <Test>
    Public Sub CallbackRejectsWorkbookAccessOnATaskWithTheSameExecutionContext()
        Dim session As New ExcelFormulaSession()
        Using book = CreateBook(session, "Book")
            session.RegisterFunction("APP.TASK",
                Function(context, args)
                    Dim operation = Task.Run(
                        Function()
                            Try
                                book.SheetNames()
                                Return False
                            Catch ex As InvalidOperationException When ex.Message.Contains("workbook callback")
                                Return True
                            End Try
                        End Function)
                    Return ExcelFormulaValue.FromBoolean(Finish(operation))
                End Function)
            book.WriteCellFormula(Sheet, 0, 0, "APP.TASK()", False)
            Assert.That(book.LookupCellValue(Of Boolean)(Address("A1"), FormulaCalculationMode.CalculateIfMissing), [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub WorkbookAccessFromTheFormulaClockFailsBeforeAcquiringTheMonitor()
        Dim options = OptionsFor()
        Dim book As OpenXmlExcelDataOperations = Nothing
        options.FormulaLocalClock =
            Function()
                Try
                    book.SheetNames()
                    Return New DateTime(2026, 1, 1)
                Catch ex As InvalidOperationException When ex.Message.Contains("workbook callback")
                    Return New DateTime(2026, 1, 6)
                End Try
            End Function
        Using opened As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book = opened
            book.WriteCellFormula(Sheet, 0, 0, "DAY(NOW())", False)
            Assert.That(book.LookupCellValue(Of Integer)(Address("A1"), FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(6))
        End Using
    End Sub

    <Test>
    Public Sub MembershipChangesCanOverlapSaveAsAndStructuralEdits()
        Dim prefix = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))
        Dim firstFile = prefix & "-a.xlsx"
        Dim secondFile = prefix & "-b.xlsx"
        Try
            Using ready As New Barrier(3), book = CreateBook(), session As New OpenXmlWorkbookSession()
                book.WriteCellValue(Sheet, 0, 0, 11)
                book.AddSheet("Other")
                session.Attach(book)
                Dim unused As Thread = Nothing
                Dim membership = StartWorker(
                    Function()
                        If Not ready.SignalAndWait(Deadline) Then Throw New TimeoutException()
                        For index = 1 To 20
                            If Not session.Detach(book) Then Throw New InvalidOperationException("The workbook was not attached.")
                            session.Attach(book)
                        Next
                        Return True
                    End Function, unused)
                Dim saving = StartWorker(
                    Function()
                        If Not ready.SignalAndWait(Deadline) Then Throw New TimeoutException()
                        For index = 1 To 10
                            book.SaveAs(If(index Mod 2 = 0, firstFile, secondFile),
                                        recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
                        Next
                        Return True
                    End Function, unused)
                Dim editing = StartWorker(
                    Function()
                        If Not ready.SignalAndWait(Deadline) Then Throw New TimeoutException()
                        For index = 1 To 10
                            book.RenameWorksheet("Other", "Renamed", True)
                            book.RenameWorksheet("Renamed", "Other", True)
                        Next
                        Return True
                    End Function, unused)
                Finish(Task.WhenAll(membership, saving, editing))
                Assert.That(book.SheetNames(), [Is].EqualTo({Sheet, "Other"}))
                Assert.That(book.FilePath, [Is].EqualTo(firstFile))
                Assert.That(session.Detach(book), [Is].True)
                session.Attach(book)
                Dim link = New Uri(book.TemporaryWorkbookName, UriKind.Relative)
                Assert.That(session.ResolveTemporaryLink(link), [Is].EqualTo(New Uri(firstFile)))
                Using saved As New OpenXmlExcelDataOperations(firstFile, OpenMode.OpenExistingFile, OptionsFor())
                    Assert.That(Cached(saved, 0), [Is].EqualTo(11.0))
                    Assert.That(saved.SheetNames()(1), [Is].AnyOf("Other", "Renamed"))
                End Using
            End Using
        Finally
            File.Delete(firstFile)
            File.Delete(secondFile)
        End Try
    End Sub

    Private Shared Function StartWorker(Of T)(action As Func(Of T), ByRef worker As Thread) As Task(Of T)
        Dim result As New TaskCompletionSource(Of T)(TaskCreationOptions.RunContinuationsAsynchronously)
        worker = New Thread(
            Sub()
                Try
                    result.SetResult(action())
                Catch ex As Exception
                    result.SetException(ex)
                End Try
            End Sub) With {.IsBackground = True}
        worker.Start()
        Return result.Task
    End Function

    Private Shared Function IsWaiting(worker As Thread) As Boolean
        Return (worker.ThreadState And ThreadState.WaitSleepJoin) <> 0
    End Function

    Private Shared Sub WaitForSignal(signal As ManualResetEventSlim)
        If Not signal.Wait(Deadline) Then Throw New TimeoutException("The other worker did not signal.")
    End Sub

    Private Shared Sub Finish(work As Task)
        Assert.That(Task.WhenAny(work, Task.Delay(Deadline)).GetAwaiter().GetResult(), [Is].SameAs(work))
        work.GetAwaiter().GetResult()
    End Sub

    Private Shared Function Finish(Of T)(work As Task(Of T)) As T
        Finish(DirectCast(work, Task))
        Return work.GetAwaiter().GetResult()
    End Function

    Private Shared Function WriteSeries(book As OpenXmlExcelDataOperations, ready As Barrier, last As Integer) As Boolean
        If Not ready.SignalAndWait(Deadline) Then Throw New TimeoutException()
        For value = 1 To last
            book.WriteCellValue(Sheet, 0, 0, value)
        Next
        Return True
    End Function

    Private Shared Function CreateBook(Optional session As ExcelFormulaSession = Nothing, Optional name As String = Nothing,
                                       Optional automatic As Boolean = False) As OpenXmlExcelDataOperations
        Return New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, OptionsFor(session, name, automatic))
    End Function

    Private Shared Function OptionsFor(Optional session As ExcelFormulaSession = Nothing, Optional name As String = Nothing,
                                       Optional automatic As Boolean = False) As ExcelDataOperationsOptions
        Return New ExcelDataOperationsOptions(WriteProtectionMode.ReadWrite) With {
            .FormulaSession = session, .FormulaWorkbookName = name, .CalculateOnCellEdit = automatic,
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
    End Function

    Private Shared Function Address(value As String) As ExcelCell
        Return New ExcelCell(Sheet, value, ExcelCell.ValueTypes.All)
    End Function

    Private Shared Function Cached(book As OpenXmlExcelDataOperations, column As Integer) As Double
        Return book.LookupCellValue(Of Double)(Sheet, 0, column, FormulaCalculationMode.UseCachedValueOnly)
    End Function
End Class
