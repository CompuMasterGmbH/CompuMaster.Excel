Imports System.IO

Namespace ExcelOps

    ''' <summary>Provides application-owned Office extensible encryption for a specific provider identifier.</summary>
    Public Interface IOpenXmlExtensibleEncryptionProvider

        ''' <summary>Gets the identifier written in the Office extensible encryption header.</summary>
        ReadOnly Property ProviderId As Guid

        ''' <summary>Authenticates and decrypts a matching Office compound container.</summary>
        ''' <param name="container">A read-only, seekable compound container positioned at its beginning. Leave it open.</param>
        ''' <param name="maximumPlaintextBytes">The maximum allowed length of the decrypted ZIP package.</param>
        ''' <returns>A readable stream positioned at the start of the authenticated Open XML ZIP package. The engine disposes this stream.</returns>
        Function Decrypt(container As Stream, maximumPlaintextBytes As Long) As Stream

        ''' <summary>Encrypts an Open XML ZIP package into an Office extensible encryption container.</summary>
        ''' <param name="plaintext">The ZIP package positioned at its beginning. Leave it open.</param>
        ''' <param name="container">The destination for a complete compound container with a matching provider identifier. Leave it open.</param>
        Sub Encrypt(plaintext As Stream, container As Stream)

    End Interface

End Namespace
