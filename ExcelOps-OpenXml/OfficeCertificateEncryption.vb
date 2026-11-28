Imports System.IO
Imports System.Security.Cryptography
Imports System.Security.Cryptography.X509Certificates
Imports System.Xml.Linq

Namespace ExcelOps

    Partial Friend NotInheritable Class OfficePackageEncryption

        Private Shared ReadOnly CertificateNamespace As XNamespace = "http://schemas.microsoft.com/office/2006/keyEncryptor/certificate"

        Private Shared Function ReadCertificateKey(recipients As XElement(), certificateBytes As Byte(), certificate As X509Certificate2,
                                                   data As Parameters, filePath As String) As Byte()
            Using rsa = certificate.GetRSAPrivateKey()
                If rsa Is Nothing Then
                    Throw New FilePasswordProtectedMismatchException(filePath, New CryptographicException("The opening certificate must have its RSA private key."))
                End If
                For Each recipient In recipients
                    If CStr(recipient.Attribute("uri")) <> CertificateNamespace.NamespaceName Then Continue For
                    Dim element = recipient.Element(CertificateNamespace + "encryptedKey")
                    Dim field = If(element?.Attribute("x509Certificate") Is Nothing, "X509Certificate", "x509Certificate")
                    Dim recorded = DecodeAgileField(element, field)
                    If recorded.Length <> certificateBytes.Length OrElse Not EqualPrefix(certificateBytes, recorded) Then Continue For
                    Dim encryptedKey = Decode(element, "encryptedKeyValue", (rsa.KeySize + 7) \ 8)
                    Dim key = rsa.Decrypt(encryptedKey, RSAEncryptionPadding.Pkcs1)
                    Try
                        If key.Length = data.KeyBytes Then
                            Using mac = CreateHmac(data.HashName, key)
                                If EqualPrefix(mac.ComputeHash(recorded), Decode(element, "certVerifier", data.HashBytes)) Then
                                    Return TakeBytes(key, key.Length)
                                End If
                            End Using
                        End If
                    Finally
                        Clear(key)
                    End Try
                    Throw New InvalidDataException("The Office Agile certificate key failed its integrity check.")
                Next
            End Using
            Throw New FilePasswordProtectedMismatchException(filePath, New CryptographicException("The certificate does not match an Office Agile encryption recipient."))
        End Function

        Private Shared Function CreateCertificateEncryptor(encoded As Byte(), data As Parameters, key As Byte()) As XElement
            Using certificate As New X509Certificate2(encoded), rsa = certificate.GetRSAPublicKey(),
                  mac = CreateHmac(data.HashName, key)
                Dim keyNode As New XElement(CertificateNamespace + "encryptedKey",
                    Base64Attribute("encryptedKeyValue", rsa.Encrypt(key, RSAEncryptionPadding.Pkcs1)),
                    Base64Attribute("x509Certificate", encoded),
                    Base64Attribute("certVerifier", mac.ComputeHash(encoded)))
                Return New XElement(EncryptionNamespace + "keyEncryptor",
                    New XAttribute("uri", CertificateNamespace.NamespaceName), keyNode)
            End Using
        End Function

    End Class

End Namespace
