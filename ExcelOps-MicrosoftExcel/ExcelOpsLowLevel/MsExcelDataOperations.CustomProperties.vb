Imports Microsoft.VisualBasic

Namespace Global.CompuMaster.Excel.ExcelOps

    Partial Public Class MsExcelDataOperations
        Private Const OfficeStringProperty As Integer = 4

        ''' <inheritdoc/>
        Protected Overrides Function GetCustomPropertyNamesCore() As IReadOnlyList(Of String)
            Return CustomPropertyItems(Workbook.CustomDocumentProperties).
                Select(Function(item) CStr(CallByName(item, "Name", CallType.Get))).ToArray()
        End Function

        ''' <inheritdoc/>
        Protected Overrides Function GetCustomPropertyValueCore(name As String) As Object
            Dim item = FindCustomProperty(Workbook.CustomDocumentProperties, name)
            If item Is Nothing Then Return Nothing
            Return CallByName(item, "Value", CallType.Get)
        End Function

        ''' <inheritdoc/>
        Protected Overrides Sub SetCustomPropertyValueCore(name As String, value As String)
            If value.Length > 255 Then Throw New NotSupportedException("Microsoft Excel custom string properties are limited to 255 characters.")
            Dim properties = Workbook.CustomDocumentProperties
            Dim item = FindCustomProperty(properties, name)
            If item Is Nothing Then
                CallByName(properties, "Add", CallType.Method, name, False, OfficeStringProperty, value)
            Else
                If CBool(CallByName(item, "LinkToContent", CallType.Get)) Then
                    Throw New NotSupportedException("Microsoft Excel does not support replacing a linked custom document property through ExcelOps.")
                End If
                If CInt(CallByName(item, "Type", CallType.Get)) <> OfficeStringProperty Then
                    CallByName(item, "Type", CallType.Let, OfficeStringProperty)
                End If
                CallByName(item, "Value", CallType.Let, value)
            End If
        End Sub

        Private Shared Function FindCustomProperty(properties As Object, name As String) As Object
            Return CustomPropertyItems(properties).FirstOrDefault(
                Function(item) String.Equals(CStr(CallByName(item, "Name", CallType.Get)), name, StringComparison.OrdinalIgnoreCase))
        End Function

        Private Shared Iterator Function CustomPropertyItems(properties As Object) As IEnumerable(Of Object)
            Dim count = CInt(CallByName(properties, "Count", CallType.Get))
            For index = 1 To count
                Yield CallByName(properties, "Item", CallType.Get, index)
            Next
        End Function
    End Class
End Namespace
