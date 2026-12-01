Namespace ExcelOps

    ''' <summary>Specifies the password encryption used for an Open XML save.</summary>
    Public Enum OpenXmlFileEncryptionMethod
        ''' <summary>Uses Office Agile Encryption with AES-256 and SHA-512.</summary>
        Agile = 0

        ''' <summary>Uses Office Standard Encryption with AES-128 for legacy compatibility.</summary>
        StandardAes128 = 128

        ''' <summary>Uses Office Standard Encryption with AES-192 for legacy compatibility.</summary>
        StandardAes192 = 192

        ''' <summary>Uses Office Standard Encryption with AES-256 for legacy compatibility.</summary>
        StandardAes256 = 256
    End Enum

End Namespace
