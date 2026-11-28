Namespace ExcelOps

    Friend NotInheritable Class OfficeFileEncryption

        Friend ReadOnly Password As String
        Friend ReadOnly Method As OpenXmlFileEncryptionMethod
        Friend ReadOnly Certificate As Byte()
        Friend ReadOnly Provider As IOpenXmlExtensibleEncryptionProvider
        Friend ReadOnly RequiresExplicitRecipients As Boolean

        Friend Sub New(Optional password As String = Nothing, Optional method As OpenXmlFileEncryptionMethod = OpenXmlFileEncryptionMethod.Agile,
                       Optional certificate As Byte() = Nothing, Optional provider As IOpenXmlExtensibleEncryptionProvider = Nothing,
                       Optional requiresExplicitRecipients As Boolean = False)
            Me.Password = password
            Me.Method = method
            Me.Certificate = certificate
            Me.Provider = provider
            Me.RequiresExplicitRecipients = requiresExplicitRecipients
        End Sub

    End Class

End Namespace
