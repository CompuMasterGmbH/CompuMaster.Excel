Imports System.Threading

Namespace ExcelOps
    Partial Public MustInherit Class ExcelDataOperationsBase

        ''' <summary>Gets whether compound operations use the workbook monitor.</summary>
        ''' <remarks>Opting in requires every engine access to the workbook state to use the same monitor.</remarks>
        Protected Overridable ReadOnly Property SerializeWorkbookOperations As Boolean
            Get
                Return False
            End Get
        End Property

        ''' <summary>Enters the monitor for an engine that serializes workbook operations.</summary>
        ''' <returns>A scope that releases the monitor when disposed.</returns>
        Protected Function LockWorkbookOperation() As WorkbookOperationScope
            If Not SerializeWorkbookOperations Then Return Nothing
            WorkbookApplicationCallback.ThrowIfActive()
            Return New WorkbookOperationScope(WorkbookSaveLock)
        End Function

        ''' <summary>Holds a workbook monitor for the duration of a synchronous operation.</summary>
        Protected Structure WorkbookOperationScope
            Implements IDisposable

            Private ReadOnly _gate As Object

            Friend Sub New(gate As Object)
                If Monitor.IsEntered(gate) Then Return
                Monitor.Enter(gate)
                _gate = gate
            End Sub

            ''' <inheritdoc/>
            Public Sub Dispose() Implements IDisposable.Dispose
                If _gate IsNot Nothing Then Monitor.Exit(_gate)
            End Sub
        End Structure

        ''' <summary>Executes a complete sheet transfer, including validation and result construction.</summary>
        ''' <typeparam name="T">The result of the transfer workflow.</typeparam>
        ''' <param name="targetWorkbook">The workbook receiving transferred sheets.</param>
        ''' <param name="move">Whether the source sheets are removed.</param>
        ''' <param name="operation">The engine workflow to execute.</param>
        ''' <returns>The result of the transfer workflow.</returns>
        Protected Overridable Function ExecuteSheetTransferOperation(Of T)(targetWorkbook As ExcelDataOperationsBase,
                                                                            move As Boolean, operation As Func(Of T)) As T
            Return operation()
        End Function

        ''' <summary>Reloads the workbook associated with the current file path.</summary>
        Protected Overridable Sub ReloadFromFileCore()
            SyncLock WorkbookSaveLock
                LoadAndInitializeWorkbookFile(FilePath, LoadOptions)
            End SyncLock
        End Sub
    End Class

    Friend NotInheritable Class WorkbookApplicationCallback
        Private Shared ReadOnly Current As New AsyncLocal(Of WorkbookApplicationCallback)
        Private _active As Integer = 1

        Private Sub New()
        End Sub

        Friend Shared Sub ThrowIfActive()
            Dim callback = Current.Value
            If callback IsNot Nothing AndAlso Volatile.Read(callback._active) <> 0 Then
                Throw New InvalidOperationException("A workbook operation cannot run from a workbook callback. Use the formula context to read cells.")
            End If
        End Sub

        Friend Shared Sub Run(callback As Action)
            Invoke(Function()
                       callback()
                       Return True
                   End Function)
        End Sub

        Friend Shared Function Invoke(Of T)(callback As Func(Of T)) As T
            Dim previous = Current.Value
            Dim invocation As New WorkbookApplicationCallback()
            Current.Value = invocation
            Try
                Return callback()
            Finally
                Volatile.Write(invocation._active, 0)
                Current.Value = previous
            End Try
        End Function

        Friend Shared Function ReadThroughFormulaContext(Of T)(read As Func(Of T)) As T
            Dim previous = Current.Value
            Current.Value = Nothing
            Try
                Return read()
            Finally
                Current.Value = previous
            End Try
        End Function
    End Class
End Namespace
