Imports DocumentFormat.OpenXml.CustomProperties
Imports DocumentFormat.OpenXml.Packaging

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        Private _editedCustomProperties As XlsxCustomProperties

        ''' <inheritdoc/>
        Protected Overrides Function GetCustomPropertyNamesCore() As IReadOnlyList(Of String)
            Return ReadCustomProperties().Names()
        End Function

        ''' <inheritdoc/>
        Protected Overrides Function GetCustomPropertyValueCore(name As String) As Object
            Return ReadCustomProperties().GetValue(name)
        End Function

        ''' <inheritdoc/>
        Protected Overrides Sub SetCustomPropertyValueCore(name As String, value As String)
            Dim properties = ReadCustomProperties()
            If Not properties.SetValue(name, value) Then Return
            _editedCustomProperties = properties
            MarkUnsaved()
        End Sub

        Private Function ReadCustomProperties() As XlsxCustomProperties
            If _document Is Nothing Then Throw New InvalidOperationException("The workbook is closed or uninitialized.")
            Return If(_editedCustomProperties, XlsxCustomProperties.Load(_document.CustomFilePropertiesPart?.Properties?.OuterXml))
        End Function

        Private Sub SaveEditedCustomProperties(target As SpreadsheetDocument)
            If _editedCustomProperties Is Nothing Then Return
            Dim part = If(target.CustomFilePropertiesPart, target.AddCustomFilePropertiesPart())
            part.Properties = New Properties(_editedCustomProperties.Xml)
            part.Properties.Save()
        End Sub
    End Class
End Namespace
