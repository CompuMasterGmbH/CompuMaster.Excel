Imports System.Globalization
Imports System.Xml

Namespace ExcelOps

    Partial Public MustInherit Class ExcelDataOperationsBase

        ''' <summary>Returns the names of the workbook's custom document properties.</summary>
        ''' <returns>A snapshot of the stored names. Built-in document properties are excluded.</returns>
        ''' <exception cref="NotSupportedException">The engine does not support custom document properties.</exception>
        Public Function GetCustomPropertyNames() As IReadOnlyList(Of String)
            Using LockWorkbookOperation()
                Return GetCustomPropertyNamesCore()
            End Using
        End Function

        ''' <summary>Reads a custom document property from the workbook.</summary>
        ''' <param name="name">The property name, matched without regard to case.</param>
        ''' <returns>The typed value, or <see langword="Nothing"/> if the property is missing. A stored empty string is returned as an empty string.</returns>
        ''' <exception cref="NotSupportedException">The engine does not support the property or its stored value type.</exception>
        Public Function GetCustomPropertyValue(name As String) As Object
            If String.IsNullOrWhiteSpace(name) Then Throw New ArgumentException("Supply a property name.", NameOf(name))
            Using LockWorkbookOperation()
                Return GetCustomPropertyValueCore(name)
            End Using
        End Function

        ''' <summary>Sets a custom workbook document property to a string.</summary>
        ''' <param name="name">The property name, matched without regard to case.</param>
        ''' <param name="value">The value to store. Pass an empty string to keep the property present with an empty value.</param>
        ''' <exception cref="NotSupportedException">The engine cannot store the property or value.</exception>
        Public Sub SetCustomPropertyValue(name As String, value As String)
            If String.IsNullOrWhiteSpace(name) Then Throw New ArgumentException("Supply a property name.", NameOf(name))
            If value Is Nothing Then Throw New ArgumentNullException(NameOf(value))
            XmlConvert.VerifyXmlChars(name)
            XmlConvert.VerifyXmlChars(value)
            Using LockWorkbookOperation()
                SetCustomPropertyValueCore(name, value)
            End Using
        End Sub

        ''' <inheritdoc cref="GetCustomPropertyNames"/>
        Protected Overridable Function GetCustomPropertyNamesCore() As IReadOnlyList(Of String)
            Throw New NotSupportedException(EngineName & " does not support custom document properties.")
        End Function

        ''' <inheritdoc cref="GetCustomPropertyValue(String)"/>
        Protected Overridable Function GetCustomPropertyValueCore(name As String) As Object
            Throw New NotSupportedException(EngineName & " does not support custom document properties.")
        End Function

        ''' <inheritdoc cref="SetCustomPropertyValue(String, String)"/>
        Protected Overridable Sub SetCustomPropertyValueCore(name As String, value As String)
            Throw New NotSupportedException(EngineName & " does not support custom document properties.")
        End Sub

        ''' <summary>Reads and edits the standard XLSX custom property XML.</summary>
        Protected NotInheritable Class XlsxCustomProperties
            Private Const PropertiesNamespace As String = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
            Private Const ValueNamespace As String = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
            Private ReadOnly _document As XmlDocument

            ''' <summary>Uses the document containing the custom properties.</summary>
            ''' <param name="document">The document whose custom properties this instance reads and edits.</param>
            Public Sub New(document As XmlDocument)
                _document = document
            End Sub

            ''' <summary>Loads the custom properties from XLSX package markup.</summary>
            ''' <param name="xml">The saved markup, or an empty value for a workbook without custom properties.</param>
            ''' <returns>The properties backed by their original XML types.</returns>
            Public Shared Function Load(xml As String) As XlsxCustomProperties
                Dim document As New XmlDocument With {.PreserveWhitespace = True, .XmlResolver = Nothing}
                If String.IsNullOrEmpty(xml) Then
                    document.AppendChild(document.CreateElement("Properties", PropertiesNamespace))
                Else
                    document.LoadXml(xml)
                End If
                Return New XlsxCustomProperties(document)
            End Function

            ''' <summary>Gets the serialized custom property element.</summary>
            Public ReadOnly Property Xml As String
                Get
                    Return _document.DocumentElement.OuterXml
                End Get
            End Property

            ''' <summary>Returns the stored names of the custom properties.</summary>
            ''' <returns>The names in document order.</returns>
            Public Function Names() As String()
                Return Properties().Select(Function(item) item.GetAttribute("name")).ToArray()
            End Function

            ''' <summary>Reads the stored scalar value of a custom property.</summary>
            ''' <param name="name">The custom property name.</param>
            ''' <returns>The typed value, or <see langword="Nothing"/> when the property is absent.</returns>
            Public Function GetValue(name As String) As Object
                Dim item = FindProperty(name)
                If item Is Nothing Then Return Nothing
                Dim value = item.ChildNodes.OfType(Of XmlElement)().FirstOrDefault()
                If value?.NamespaceURI <> ValueNamespace Then
                    Throw New NotSupportedException($"Custom document property '{name}' does not have a supported value.")
                End If
                Dim text = value.InnerText
                Select Case value.LocalName
                    Case "lpstr", "lpwstr", "bstr" : Return text
                    Case "bool" : Return XmlConvert.ToBoolean(text)
                    Case "i1" : Return XmlConvert.ToSByte(text)
                    Case "i2" : Return XmlConvert.ToInt16(text)
                    Case "i4", "int" : Return XmlConvert.ToInt32(text)
                    Case "i8" : Return XmlConvert.ToInt64(text)
                    Case "ui1" : Return XmlConvert.ToByte(text)
                    Case "ui2" : Return XmlConvert.ToUInt16(text)
                    Case "ui4", "uint" : Return XmlConvert.ToUInt32(text)
                    Case "ui8" : Return XmlConvert.ToUInt64(text)
                    Case "r4" : Return XmlConvert.ToSingle(text)
                    Case "r8" : Return XmlConvert.ToDouble(text)
                    Case "decimal", "cy" : Return XmlConvert.ToDecimal(text)
                    Case "date", "filetime" : Return XmlConvert.ToDateTime(text, XmlDateTimeSerializationMode.RoundtripKind)
                    Case Else : Throw New NotSupportedException($"Custom document property '{name}' uses the unsupported value type '{value.LocalName}'.")
                End Select
            End Function

            ''' <summary>Sets one property's value and retains the other elements as stored.</summary>
            ''' <param name="name">The custom property name.</param>
            ''' <param name="value">The string value to store.</param>
            ''' <returns>Whether the XML changed.</returns>
            Public Function SetValue(name As String, value As String) As Boolean
                Dim item = FindProperty(name)
                If item Is Nothing Then
                    Dim taken As New HashSet(Of String)(Properties().Select(Function(propertyItem) propertyItem.GetAttribute("pid")), StringComparer.Ordinal)
                    Dim id = 2
                    While taken.Contains(id.ToString(CultureInfo.InvariantCulture))
                        id += 1
                    End While
                    item = _document.CreateElement("property", PropertiesNamespace)
                    item.SetAttribute("fmtid", "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}")
                    item.SetAttribute("pid", id.ToString(CultureInfo.InvariantCulture))
                    item.SetAttribute("name", name)
                    _document.DocumentElement.AppendChild(item)
                Else
                    Dim current = item.ChildNodes.OfType(Of XmlElement)().FirstOrDefault()
                    If current?.LocalName = "lpwstr" AndAlso current.NamespaceURI = ValueNamespace AndAlso
                       Not item.HasAttribute("linkTarget") AndAlso String.Equals(current.InnerText, value, StringComparison.Ordinal) Then Return False
                    While item.HasChildNodes
                        item.RemoveChild(item.FirstChild)
                    End While
                    item.RemoveAttribute("linkTarget")
                End If
                Dim stringValue = _document.CreateElement("vt", "lpwstr", ValueNamespace)
                stringValue.InnerText = value
                item.AppendChild(stringValue)
                Return True
            End Function

            Private Function Properties() As IEnumerable(Of XmlElement)
                Return _document.DocumentElement.ChildNodes.OfType(Of XmlElement)().
                    Where(Function(item) item.LocalName = "property" AndAlso item.NamespaceURI = PropertiesNamespace)
            End Function

            Private Function FindProperty(name As String) As XmlElement
                Return Properties().FirstOrDefault(Function(item) String.Equals(item.GetAttribute("name"), name, StringComparison.OrdinalIgnoreCase))
            End Function
        End Class
    End Class
End Namespace
