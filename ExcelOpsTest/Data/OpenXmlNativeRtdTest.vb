Imports System.IO
Imports System.Reflection
Imports System.Runtime.InteropServices
Imports System.Threading
Imports System.Threading.Tasks
Imports CompuMaster.Excel.ExcelOps
Imports Microsoft.Office.Interop.Excel
Imports NUnit.Framework

<TestFixture>
<Platform("Win")>
Public Class OpenXmlNativeRtdTest

    <Test>
    Public Sub ReusesSubscriptionsAndReceivesChangesOnTheComApartment()
        Dim provider As New TestServer()
        Using updated As New ManualResetEventSlim()
            Using client As New OpenXmlNativeRtdClient(Sub(sender) updated.Set(), Function(progId) provider)
                Dim topics = {"Hall1", "Temperature"}
                Assert.That(client.Read("Example.Rtd", topics).Value, [Is].EqualTo(21.0))
                Assert.That(client.Read("example.rtd", topics).Value, [Is].EqualTo(21.0))
                Assert.That(provider.Subscriptions, [Is].EqualTo(1))
                Assert.That(provider.Apartment, [Is].EqualTo(ApartmentState.STA))

                provider.Notify(22)
                Assert.That(updated.Wait(TimeSpan.FromSeconds(5)), [Is].True)
                Assert.That(client.Read("Example.Rtd", topics).Value, [Is].EqualTo(22.0))
            End Using
        End Using
        Assert.That(provider.Unsubscriptions, [Is].EqualTo(1))
        Assert.That(provider.Terminated, [Is].True)
    End Sub

    <Test>
    Public Sub ReportsUnavailableNativeServersAsExcelErrors()
        Using client As New OpenXmlNativeRtdClient(Sub(sender) Return, Function(progId) Nothing)
            Assert.That(client.Read("Example.Rtd", {"Temperature"}).Value, [Is].EqualTo("#N/A"))
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub WorkbookReleasesItsMonitorBeforeNativeRtdTermination(reload As Boolean)
        Dim persistedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Dim timeout = TimeSpan.FromSeconds(10)
        Try
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
                .DisableCalculationEngine = False, .DisableInitialCalculation = True, .CalculateOnCellEdit = True,
                .AllowedNativeRtdProgIds = {"Example.Rtd"}
            }
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), ExcelDataOperationsBase.OpenMode.CreateFile, options),
                  terminating As New ManualResetEventSlim(), release As New ManualResetEventSlim()
                book.WriteCellValue("Sheet1", 0, 0, 11)
                book.SaveAs(persistedPath, recalculateWorkbook:=False, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                Dim server As New TestServer With {
                    .OnTerminate = Sub()
                                       terminating.Set()
                                       If Not release.Wait(timeout) Then Throw New TimeoutException("RTD termination was not released.")
                                   End Sub
                }
                Dim callback = GetType(OpenXmlExcelDataOperations).GetMethod("QueueNativeRtdCalculation", BindingFlags.Instance Or BindingFlags.NonPublic)
                Dim notify = DirectCast(callback.CreateDelegate(GetType(Action(Of OpenXmlNativeRtdClient)), book), Action(Of OpenXmlNativeRtdClient))
                Dim client As New OpenXmlNativeRtdClient(notify, Function(progId) server)
                Dim clientField = GetType(OpenXmlExcelDataOperations).GetField("_nativeRtd", BindingFlags.Instance Or BindingFlags.NonPublic)
                clientField.SetValue(book, client)
                Assert.That(client.Read("Example.Rtd", {"Hall1", "Temperature"}).Value, [Is].EqualTo(21.0))
                server.Notify(22)

                Dim lifecycle = Task.Run(
                    Sub()
                        If reload Then
                            book.ReloadFromFile()
                        Else
                            book.Close()
                        End If
                    End Sub)
                Try
                    Assert.That(terminating.Wait(timeout), [Is].True)
                    Dim reader = Task.Run(
                        Function()
                            If book.IsClosed Then Return -1
                            Return book.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly)
                        End Function)
                    Assert.That(reader.Wait(timeout), [Is].True, "Workbook access must not wait for the retired STA.")
                    Assert.That(reader.GetAwaiter().GetResult(), [Is].EqualTo(If(reload, 11, -1)))
                Finally
                    release.Set()
                End Try
                Assert.That(lifecycle.Wait(timeout), [Is].True)
                lifecycle.GetAwaiter().GetResult()
                Assert.That(server.Terminated, [Is].True)
                Assert.That(clientField.GetValue(book), [Is].Null)
            End Using
        Finally
            File.Delete(persistedPath)
        End Try
    End Sub

    Private NotInheritable Class TestServer
        Implements IRtdServer

        Private _callback As IRTDUpdateEvent
        Private _topicId As Integer
        Private _value As Integer = 21

        Friend Subscriptions As Integer
        Friend Unsubscriptions As Integer
        Friend Apartment As ApartmentState
        Friend Terminated As Boolean
        Friend OnTerminate As System.Action

        Public Function ServerStart(callback As IRTDUpdateEvent) As Integer Implements IRtdServer.ServerStart
            Apartment = Thread.CurrentThread.GetApartmentState()
            _callback = callback
            Dim unknown = Marshal.GetIUnknownForObject(callback)
            Try
                Dim eventInterface = New Guid("A43788C1-D91B-11D3-8F39-00C04F3651B8")
                Dim pointer As IntPtr
                Marshal.ThrowExceptionForHR(Marshal.QueryInterface(unknown, eventInterface, pointer))
                Marshal.Release(pointer)
            Finally
                Marshal.Release(unknown)
            End Try
            Return 1
        End Function

        Public Function ConnectData(topicId As Integer, ByRef topics As Array, ByRef requestFresh As Boolean) As Object Implements IRtdServer.ConnectData
            _topicId = topicId
            Subscriptions += 1
            Assert.That(topics.Cast(Of String)(), [Is].EqualTo({"Hall1", "Temperature"}))
            Assert.That(requestFresh, [Is].True)
            Return Volatile.Read(_value)
        End Function

        Public Function RefreshData(ByRef topicCount As Integer) As Array Implements IRtdServer.RefreshData
            topicCount = 1
            Return New Object(,) {{_topicId}, {Volatile.Read(_value)}}
        End Function

        Public Sub DisconnectData(topicId As Integer) Implements IRtdServer.DisconnectData
            Assert.That(topicId, [Is].EqualTo(_topicId))
            Unsubscriptions += 1
        End Sub

        Public Function Heartbeat() As Integer Implements IRtdServer.Heartbeat
            Return 1
        End Function

        Public Sub ServerTerminate() Implements IRtdServer.ServerTerminate
            OnTerminate?.Invoke()
            Terminated = True
        End Sub

        Friend Sub Notify(value As Integer)
            Volatile.Write(_value, value)
            _callback.UpdateNotify()
        End Sub
    End Class
End Class
