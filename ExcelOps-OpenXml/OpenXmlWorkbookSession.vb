Imports System.Collections.Concurrent

Namespace ExcelOps

    ''' <summary>Coordinates structural reference updates between open Open XML workbooks.</summary>
    ''' <remarks>
    ''' Attach workbooks that should participate in updates. The session identifies links by saved path or
    ''' by a temporary name assigned to each unsaved workbook. Save dependent workbooks while they are
    ''' attached to persist changes to their link targets. Closed workbooks do not participate.
    ''' Disposing the session detaches its workbooks.
    ''' </remarks>
    Public NotInheritable Class OpenXmlWorkbookSession
        Implements IDisposable

        Private ReadOnly _workbooks As New List(Of OpenXmlExcelDataOperations)
        Private ReadOnly _temporaryLinks As New ConcurrentDictionary(Of String, Uri)(StringComparer.Ordinal)
        Private _disposed As Boolean

        ''' <summary>Attaches an open workbook to this session.</summary>
        ''' <param name="workbook">The open workbook to attach.</param>
        ''' <exception cref="ArgumentNullException"><paramref name="workbook"/> is null.</exception>
        ''' <exception cref="InvalidOperationException">The workbook is closed or attached to another session.</exception>
        ''' <exception cref="ObjectDisposedException">The session is disposed.</exception>
        Public Sub Attach(workbook As OpenXmlExcelDataOperations)
            WorkbookApplicationCallback.ThrowIfActive()
            If workbook Is Nothing Then Throw New ArgumentNullException(NameOf(workbook))
            SyncLock OpenXmlExcelDataOperations.WorkbookSessionLock
                If _disposed Then Throw New ObjectDisposedException(NameOf(OpenXmlWorkbookSession))
                OpenXmlExcelDataOperations.WithLockedWorkbooks({workbook},
                    Function()
                        If workbook.IsClosed Then Throw New InvalidOperationException("The workbook is closed.")
                        If workbook.WorkbookSession Is Me Then Return False
                        If workbook.WorkbookSession IsNot Nothing Then
                            Throw New InvalidOperationException("The workbook is already attached to another session.")
                        End If
                        workbook.RegisterTemporaryWorkbookLink(Me)
                        _workbooks.Add(workbook)
                        workbook.WorkbookSession = Me
                        Return True
                    End Function)
            End SyncLock
        End Sub

        ''' <summary>Detaches a workbook from this session.</summary>
        ''' <param name="workbook">The workbook to detach.</param>
        ''' <returns>True if the workbook was attached to this session.</returns>
        Public Function Detach(workbook As OpenXmlExcelDataOperations) As Boolean
            WorkbookApplicationCallback.ThrowIfActive()
            SyncLock OpenXmlExcelDataOperations.WorkbookSessionLock
                If Not _workbooks.Contains(workbook) Then Return False
                Return OpenXmlExcelDataOperations.WithLockedWorkbooks({workbook},
                    Function()
                        _workbooks.Remove(workbook)
                        workbook.WorkbookSession = Nothing
                        Return True
                    End Function)
            End SyncLock
        End Function

        ''' <inheritdoc/>
        Public Sub Dispose() Implements IDisposable.Dispose
            WorkbookApplicationCallback.ThrowIfActive()
            SyncLock OpenXmlExcelDataOperations.WorkbookSessionLock
                OpenXmlExcelDataOperations.WithLockedWorkbooks(Snapshot(),
                    Function()
                        For Each workbook In _workbooks
                            workbook.WorkbookSession = Nothing
                        Next
                        _workbooks.Clear()
                        _disposed = True
                        Return True
                    End Function)
            End SyncLock
        End Sub

        ' The caller holds WorkbookSessionLock and locks each workbook before using its document or path.
        Friend Function Snapshot() As OpenXmlExcelDataOperations()
            Return _workbooks.ToArray()
        End Function

        Friend Function ResolveTemporaryLink(link As Uri) As Uri
            If link.IsAbsoluteUri Then Return Nothing
            Dim target As Uri = Nothing
            _temporaryLinks.TryGetValue(link.OriginalString, target)
            Return target
        End Function

        Friend Function SnapshotTemporaryLinks() As IReadOnlyDictionary(Of String, Uri)
            Return _temporaryLinks.ToArray().ToDictionary(Function(entry) entry.Key, Function(entry) entry.Value, StringComparer.Ordinal)
        End Function

        Friend Sub RegisterTemporaryLink(name As String, Optional savedPath As String = Nothing)
            If String.IsNullOrEmpty(savedPath) Then
                _temporaryLinks.TryAdd(name, New Uri(name, UriKind.Relative))
            Else
                _temporaryLinks(name) = OpenXmlExcelDataOperations.WorkbookFileUri(savedPath)
            End If
        End Sub

        Friend Sub BindTemporaryLink(name As String, destination As String)
            Dim previous As Uri = Nothing
            If _temporaryLinks.TryGetValue(name, previous) Then
                _temporaryLinks.TryUpdate(name, OpenXmlExcelDataOperations.WorkbookFileUri(destination), previous)
            End If
        End Sub

    End Class

End Namespace
