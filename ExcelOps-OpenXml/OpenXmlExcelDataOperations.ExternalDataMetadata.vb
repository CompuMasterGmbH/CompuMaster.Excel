Imports System.IO
Imports System.Xml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports X15 = DocumentFormat.OpenXml.Office2013.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const SpreadsheetDataModelContentType As String = "application/vnd.openxmlformats-officedocument.model+data"
        Private Const ExcelPowerQueryNamespace As String = "http://schemas.microsoft.com/DataMashup"

        ''' <summary>Reads stored external connections, query tables and related workbook capabilities.</summary>
        ''' <returns>Detached metadata for the stored components.</returns>
        ''' <remarks>Inspects package metadata without opening a connection, resolving external locations, or returning provider credentials or command text.</remarks>
        Public Function GetWorkbookExternalData() As ExcelWorkbookExternalDataInfo
            Using LockWorkbookOperation()
                Dim root = WorkbookPart.ConnectionsPart?.Connections
                Dim connections = If(root?.Elements(Of Connection)(), Enumerable.Empty(Of Connection)()).Select(AddressOf ReadWorkbookConnection).ToArray()
                Dim queries As New List(Of ExcelQueryTableInfo)
                Dim embedded As Boolean
                For Each entry In WorkbookSheets()
                    Dim sheet = TryCast(WorkbookPart.GetPartById(entry.Id.Value), WorksheetPart)
                    If sheet Is Nothing Then Continue For
                    Dim associated As New HashSet(Of Uri)
                    For Each table In sheet.TableDefinitionParts
                        For Each part In table.QueryTableParts
                            If associated.Add(part.Uri) Then queries.Add(ReadWorkbookQuery(entry.Name.Value, part.QueryTable, CurrentTable(table).DisplayName?.Value))
                        Next
                    Next
                    For Each part In sheet.QueryTableParts
                        If associated.Add(part.Uri) Then queries.Add(ReadWorkbookQuery(entry.Name.Value, part.QueryTable, Nothing))
                    Next
                    embedded = embedded OrElse sheet.EmbeddedObjectParts.Any() OrElse sheet.EmbeddedPackageParts.Any() OrElse
                        If(sheet.Worksheet.GetFirstChild(Of OleObjects)()?.HasChildren, False)
                Next
                Dim queryMetadata = connections.Any(Function(connection) connection.IsPowerQuery) OrElse WorkbookPart.CustomXmlParts.Any(AddressOf IsWorkbookPowerQueryPart)
                Dim embeddedModel = WorkbookPart.Parts.Any(Function(item) String.Equals(item.OpenXmlPart.ContentType, SpreadsheetDataModelContentType,
                                                                                               StringComparison.OrdinalIgnoreCase))
                Return New ExcelWorkbookExternalDataInfo(connections, queries, queryMetadata, embeddedModel, embedded)
            End Using
        End Function

        ''' <summary>Changes selected saved refresh settings of a workbook connection.</summary>
        ''' <param name="connectionId">Identifier returned by <see cref="GetWorkbookExternalData"/>.</param>
        ''' <param name="refreshOnLoad">Whether to request refresh when Excel opens the workbook, or null to retain the setting.</param>
        ''' <param name="backgroundRefresh">Whether to request background refresh, or null to retain the setting.</param>
        ''' <param name="refreshIntervalMinutes">Interval in minutes. Zero disables periodic refresh, and null retains the existing interval.</param>
        ''' <remarks>Changes metadata only. Excel and the data provider determine which settings apply and how refresh is authenticated.</remarks>
        Public Sub SetWorkbookConnectionRefreshOptions(connectionId As UInteger, Optional refreshOnLoad As Boolean? = Nothing,
                                                       Optional backgroundRefresh As Boolean? = Nothing, Optional refreshIntervalMinutes As UInteger? = Nothing)
            If connectionId = 0UI Then Throw New ArgumentOutOfRangeException(NameOf(connectionId))
            If Not refreshOnLoad.HasValue AndAlso Not backgroundRefresh.HasValue AndAlso Not refreshIntervalMinutes.HasValue Then Return
            Using LockWorkbookOperation()
                Dim requiresCalculation = RecalculationRequired
                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            Dim connections = book.ConnectionsPart?.Connections
                            Dim connection = connections?.Elements(Of Connection)().SingleOrDefault(Function(item) If(item.Id?.Value, 0UI) = connectionId)
                            If connection Is Nothing Then Throw New ArgumentException("The workbook has no connection with that identifier.", NameOf(connectionId))
                            If If(connection.Deleted?.Value, False) Then Throw UnsupportedOperation("Changing refresh settings of a deleted connection")
                            If refreshOnLoad.HasValue Then connection.RefreshOnLoad = refreshOnLoad.Value
                            If backgroundRefresh.HasValue Then connection.Background = backgroundRefresh.Value
                            If refreshIntervalMinutes.HasValue Then connection.Interval = refreshIntervalMinutes.Value
                            connections.Save()
                        End Sub, resetFormulaResults:=False)
                    changes.Apply()
                End Using
                RecalculationRequired = requiresCalculation
            End Using
        End Sub

        Private Shared Function ReadWorkbookConnection(connection As Connection) As ExcelExternalConnectionInfo
            Dim provider = connection.DatabaseProperties?.Connection?.Value
            Dim powerQuery = provider IsNot Nothing AndAlso provider.IndexOf("Microsoft.Mashup.OleDb.", StringComparison.OrdinalIgnoreCase) >= 0
            Dim model = connection.Descendants(Of X15.Connection)().Any(Function(item) If(item.Model?.Value, False))
            Return New ExcelExternalConnectionInfo(If(connection.Id?.Value, 0UI), connection.Name?.Value, connection.Type?.Value,
                If(connection.RefreshOnLoad?.Value, False), If(connection.Interval?.Value, 0UI), If(connection.Background?.Value, False),
                connection.OlapProperties IsNot Nothing, powerQuery, model)
        End Function

        Private Shared Function ReadWorkbookQuery(sheetName As String, query As QueryTable, tableName As String) As ExcelQueryTableInfo
            Return New ExcelQueryTableInfo(sheetName, query.Name?.Value, query.ConnectionId?.Value, tableName,
                                           If(query.RefreshOnLoad?.Value, False), If(query.DisableRefresh?.Value, False))
        End Function

        Private Function IsWorkbookPowerQueryPart(part As CustomXmlPart) As Boolean
            Using contents = part.GetStream(FileMode.Open, FileAccess.Read), reader = XmlReader.Create(contents, PackageXmlReaderSettings())
                Return reader.MoveToContent() = XmlNodeType.Element AndAlso
                    (reader.LocalName = "DataMashup" OrElse reader.LocalName = "Mashup") AndAlso
                    String.Equals(reader.NamespaceURI, ExcelPowerQueryNamespace, StringComparison.Ordinal)
            End Using
        End Function

    End Class

End Namespace
