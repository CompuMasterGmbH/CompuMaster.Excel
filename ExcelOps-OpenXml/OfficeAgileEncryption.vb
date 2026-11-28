Imports System.Globalization
Imports System.IO
Imports System.Security.Cryptography
Imports System.Security.Cryptography.X509Certificates
Imports System.Text
Imports System.Xml
Imports System.Xml.Linq
Imports OpenMcdf

Namespace ExcelOps

    ' MS-OFFCRYPTO 2.3.4.10 through 2.3.4.15.
    Partial Friend NotInheritable Class OfficePackageEncryption

        Private Const Version As UShort = 4
        Private Const AgileFlags As UInteger = &H40UI
        Private Const SegmentBytes As Integer = 4096
        Private Const BlockBytes As Integer = 16
        Private Const WriteIterations As Integer = 100000
        Private Const PackageStreamName As String = "EncryptedPackage"

        Private Shared ReadOnly CompoundSignature As Byte() = {&HD0, &HCF, &H11, &HE0, &HA1, &HB1, &H1A, &HE1}
        Private Shared ReadOnly VerifierInputBlock As Byte() = {&HFE, &HA7, &HD2, &H76, &H3B, &H4B, &H9E, &H79}
        Private Shared ReadOnly VerifierHashBlock As Byte() = {&HD7, &HAA, &HF, &H6D, &H30, &H61, &H34, &H4E}
        Private Shared ReadOnly PackageKeyBlock As Byte() = {&H14, &H6E, &HB, &HE7, &HAB, &HAC, &HD0, &HD6}
        Private Shared ReadOnly IntegrityKeyBlock As Byte() = {&H5F, &HB2, &HAD, &H1, &HC, &HB9, &HE1, &HF6}
        Private Shared ReadOnly IntegrityValueBlock As Byte() = {&HA0, &H67, &H7F, &H2, &HB2, &H2C, &H84, &H33}
        Private Shared ReadOnly EncryptionNamespace As XNamespace = "http://schemas.microsoft.com/office/2006/encryption"
        Private Shared ReadOnly PasswordNamespace As XNamespace = "http://schemas.microsoft.com/office/2006/keyEncryptor/password"

        Private Sub New()
        End Sub

        Friend Shared Function IsCompoundFile(source As MemoryStream) As Boolean
            If source.Length < CompoundSignature.Length Then Return False
            Dim bytes = source.GetBuffer()
            For index = 0 To CompoundSignature.Length - 1
                If bytes(index) <> CompoundSignature(index) Then Return False
            Next
            Return True
        End Function

        Friend Shared Function OpenPackage(source As MemoryStream, options As ExcelDataOperationsOptions, filePath As String,
                                           limits As OpenXmlPackageLoadLimits, ByRef encryption As OfficeFileEncryption) As MemoryStream
            Dim password = options.PasswordForOpening
            Using input As New MemoryStream(source.GetBuffer(), 0, CInt(source.Length), writable:=False),
                  root = RootStorage.Open(input, StorageModeFlags.LeaveOpen Or StorageModeFlags.StrictValidation)
                Dim info As CfbStream = Nothing
                If Not root.TryOpenStream("EncryptionInfo", info) Then
                    Throw New NotSupportedException("The compound file does not contain Office workbook encryption metadata.")
                End If

                Using info
                    If info.Length > limits.MaxEncryptionInfoBytes OrElse info.Length > input.Length Then
                        Throw New InvalidDataException("The Office encryption metadata exceeds the configured size limit.")
                    End If
                    Using reader As New BinaryReader(info, Encoding.UTF8, leaveOpen:=True)
                        Dim major = reader.ReadUInt16()
                        Dim minor = reader.ReadUInt16()
                        If minor = 2US AndAlso (major = 2US OrElse major = 3US OrElse major = 4US) Then
                            Dim method As OpenXmlFileEncryptionMethod
                            Dim plaintext = OpenStandardPackage(root, reader, input.Length, password, filePath, limits, method)
                            encryption = New OfficeFileEncryption(password:=password, method:=method)
                            Return plaintext
                        End If
                        If minor = 3US AndAlso (major = 3US OrElse major = 4US) Then
                            Dim provider = options.OpenXmlExtensibleEncryptionProvider
                            Dim plaintext = OpenExtensiblePackage(input, root, reader, limits, provider)
                            encryption = New OfficeFileEncryption(provider:=provider)
                            Return plaintext
                        End If
                        If major <> Version OrElse minor <> Version Then
                            Throw New NotSupportedException("This Office encryption provider is not supported. A password-based Standard or Agile encryption header is required.")
                        End If
                        If reader.ReadUInt32() <> AgileFlags Then Throw New InvalidDataException("Invalid Office Agile Encryption header.")
                    End Using
                    Dim settings As New XmlReaderSettings With {
                        .DtdProcessing = DtdProcessing.Prohibit,
                        .XmlResolver = Nothing,
                        .MaxCharactersInDocument = limits.MaxEncryptionInfoBytes
                    }
                    Dim metadata As XElement
                    Using reader = XmlReader.Create(info, settings)
                        metadata = XDocument.Load(reader).Root
                    End Using
                    If metadata Is Nothing OrElse metadata.Name <> EncryptionNamespace + "encryption" Then
                        Throw New InvalidDataException("Invalid Office Agile Encryption metadata.")
                    End If

                    Dim keyData = ReadParameters(metadata.Element(EncryptionNamespace + "keyData"))
                    Dim integrity = metadata.Element(EncryptionNamespace + "dataIntegrity")
                    Dim encryptors = metadata.Element(EncryptionNamespace + "keyEncryptors")
                    If encryptors Is Nothing Then Throw New InvalidDataException("Missing Office Agile key encryptors.")
                    Dim recipients = encryptors.Elements(EncryptionNamespace + "keyEncryptor").ToArray()
                    Dim passwordKey = recipients.FirstOrDefault(Function(item) CStr(item.Attribute("uri")) = PasswordNamespace.NamespaceName)?.
                        Element(PasswordNamespace + "encryptedKey")
                    Dim matchingCertificate As Byte() = Nothing
                    Dim key As Byte() = Nothing
                    Using encryptedPackage = OpenEncryptedPackageStream(root)
                        Dim size = ReadPackageSize(encryptedPackage, input.Length, limits, keyData.CipherBlockBytes)
                        Try
                            If options.OpenXmlCertificateForOpening IsNot Nothing Then
                                matchingCertificate = options.OpenXmlCertificateForOpening.RawData
                                key = ReadCertificateKey(recipients, matchingCertificate, options.OpenXmlCertificateForOpening, keyData, filePath)
                            ElseIf passwordKey IsNot Nothing Then
                                RequireOpeningPassword(password, filePath)
                                key = ReadAgilePasswordKey(passwordKey, password, keyData, limits, filePath)
                            Else
                                Throw New NotSupportedException("Supply an opening certificate for a certificate-encrypted Office workbook.")
                            End If
                            VerifyIntegrity(encryptedPackage, integrity, keyData, key)
                            encryptedPackage.Position = 8
                            Dim plaintext As New MemoryStream(CInt(size))
                            Try
                                TransformPackage(encryptedPackage, plaintext, size, keyData, key, encrypt:=False)
                                plaintext.Position = 0
                                encryption = New OfficeFileEncryption(password:=If(matchingCertificate Is Nothing, password, Nothing),
                                    certificate:=matchingCertificate, requiresExplicitRecipients:=recipients.Length > 1)
                                Return plaintext
                            Catch
                                Clear(plaintext.GetBuffer())
                                plaintext.Dispose()
                                Throw
                            End Try
                        Finally
                            Clear(key)
                        End Try
                    End Using
                End Using
            End Using
        End Function

        Private Shared Function ReadAgilePasswordKey(passwordKey As XElement, password As String, keyData As Parameters,
                                                     limits As OpenXmlPackageLoadLimits, filePath As String) As Byte()
            Dim spinCount = RequiredInt(passwordKey, "spinCount")
            If spinCount < 0 OrElse spinCount > limits.MaxPasswordHashIterations Then
                Throw New InvalidDataException("The Office password hash iteration count exceeds the configured limit.")
            End If
            Dim passwordData = ReadParameters(passwordKey)
            Dim passwordHash = HashPassword(password, passwordData, spinCount)
            Try
                VerifyPassword(passwordKey, passwordData, passwordHash, filePath)
                Dim padded = PasswordField(Decode(passwordKey, "encryptedKeyValue", Aligned(keyData.KeyBytes, passwordData.CipherBlockBytes)),
                                            passwordData, passwordHash, PackageKeyBlock, encrypt:=False)
                Try
                    Return TakeBytes(padded, keyData.KeyBytes)
                Finally
                    Clear(padded)
                End Try
            Finally
                Clear(passwordHash)
            End Try
        End Function

        Private Shared Sub WriteAgilePackage(plaintext As Stream, destination As Stream, encryption As OfficeFileEncryption)
            Dim packageData As New Parameters(RandomBytes(BlockBytes), 32, "SHA512", 64)
            Dim passwordData As New Parameters(RandomBytes(BlockBytes), 32, "SHA512", 64)
            Dim key = RandomBytes(packageData.KeyBytes)
            Dim integrityKey = RandomBytes(packageData.HashBytes)
            Dim verifier = RandomBytes(BlockBytes)
            Dim passwordHash As Byte() = Nothing

            Try
                If encryption.Password IsNot Nothing Then passwordHash = HashPassword(encryption.Password, passwordData, WriteIterations)
                Using root = RootStorage.Create(destination, OpenMcdf.Version.V3, StorageModeFlags.LeaveOpen)
                    Dim tag As Byte()
                    Using package = root.CreateStream(PackageStreamName)
                        Using writer As New BinaryWriter(package, Encoding.UTF8, leaveOpen:=True)
                            writer.Write(plaintext.Length)
                        End Using
                        plaintext.Position = 0
                        TransformPackage(plaintext, package, plaintext.Length, packageData, key, encrypt:=True)
                        package.Position = 0
                        Using mac = CreateHmac(packageData.HashName, integrityKey)
                            tag = mac.ComputeHash(package)
                        End Using
                    End Using

                    Dim recipient As XElement
                    If encryption.Certificate Is Nothing Then
                        Dim keyNode = ParameterElement(PasswordNamespace + "encryptedKey", passwordData)
                        keyNode.Add(New XAttribute("spinCount", WriteIterations),
                            Base64Attribute("encryptedVerifierHashInput", PasswordField(verifier, passwordData, passwordHash, VerifierInputBlock, encrypt:=True)),
                            Base64Attribute("encryptedVerifierHashValue", PasswordField(Hash(passwordData.HashName, verifier), passwordData, passwordHash, VerifierHashBlock, encrypt:=True)),
                            Base64Attribute("encryptedKeyValue", PasswordField(key, passwordData, passwordHash, PackageKeyBlock, encrypt:=True)))
                        recipient = New XElement(EncryptionNamespace + "keyEncryptor", New XAttribute("uri", PasswordNamespace.NamespaceName), keyNode)
                    Else
                        recipient = CreateCertificateEncryptor(encryption.Certificate, packageData, key)
                    End If
                    Dim integrity = New XElement(EncryptionNamespace + "dataIntegrity",
                        Base64Attribute("encryptedHmacKey", PackageField(integrityKey, packageData, key, IntegrityKeyBlock, encrypt:=True)),
                        Base64Attribute("encryptedHmacValue", PackageField(tag, packageData, key, IntegrityValueBlock, encrypt:=True)))
                    Dim xml = New XDocument(New XElement(EncryptionNamespace + "encryption",
                        New XAttribute(XNamespace.Xmlns + "p", PasswordNamespace.NamespaceName),
                        New XAttribute(XNamespace.Xmlns + "c", CertificateNamespace.NamespaceName),
                        ParameterElement(EncryptionNamespace + "keyData", packageData), integrity,
                        New XElement(EncryptionNamespace + "keyEncryptors", recipient)))
                    Using info = root.CreateStream("EncryptionInfo")
                        Using header As New BinaryWriter(info, Encoding.UTF8, leaveOpen:=True)
                            header.Write(Version)
                            header.Write(Version)
                            header.Write(AgileFlags)
                        End Using
                        Using writer = XmlWriter.Create(info, New XmlWriterSettings With {.Encoding = New UTF8Encoding(False)})
                            xml.Save(writer)
                        End Using
                    End Using
                    OfficeEncryptionDataSpaces.Write(root)
                End Using
            Finally
                Clear(passwordHash)
                Clear(key)
                Clear(integrityKey)
                Clear(verifier)
            End Try
        End Sub

        Private Shared Sub VerifyPassword(element As XElement, data As Parameters, passwordHash As Byte(), filePath As String)
            Dim verifier = PasswordField(Decode(element, "encryptedVerifierHashInput", Aligned(data.Salt.Length, data.CipherBlockBytes)), data, passwordHash, VerifierInputBlock, encrypt:=False)
            Dim expected = PasswordField(Decode(element, "encryptedVerifierHashValue", Aligned(data.HashBytes, data.CipherBlockBytes)), data, passwordHash, VerifierHashBlock, encrypt:=False)
            Try
                If Not EqualPrefix(Hash(data.HashName, TakeBytes(verifier, data.Salt.Length)), expected) Then
                    Throw New FilePasswordProtectedMismatchException(filePath, New CryptographicException("The opening password is incorrect."))
                End If
            Finally
                Clear(verifier)
                Clear(expected)
            End Try
        End Sub

        Private Shared Sub VerifyIntegrity(package As CfbStream, integrity As XElement, data As Parameters, key As Byte())
            ' Office uses a hash-sized HMAC key. Accept the salt-sized key described by MS-OFFCRYPTO too.
            Dim encryptedKey = Decode(integrity, "encryptedHmacKey", Aligned(data.HashBytes, data.CipherBlockBytes), Aligned(data.Salt.Length, data.CipherBlockBytes))
            Dim macKey = PackageField(encryptedKey, data, key, IntegrityKeyBlock, encrypt:=False)
            Dim expected = PackageField(Decode(integrity, "encryptedHmacValue", Aligned(data.HashBytes, data.CipherBlockBytes)), data, key, IntegrityValueBlock, encrypt:=False)
            Try
                package.Position = 0
                Using mac = CreateHmac(data.HashName, macKey)
                    If Not EqualPrefix(mac.ComputeHash(package), expected) Then
                        Throw New InvalidDataException("The encrypted Office workbook failed its integrity check.")
                    End If
                End Using
            Finally
                Clear(macKey)
                Clear(expected)
            End Try
        End Sub

        Private Shared Sub TransformPackage(source As Stream, destination As Stream, size As Long, data As Parameters, key As Byte(), encrypt As Boolean)
            Using reader As New BinaryReader(source, Encoding.UTF8, leaveOpen:=True)
                Dim segment As Integer
                While size > 0
                    Dim count = CInt(Math.Min(SegmentBytes, size))
                    Dim readSize = If(encrypt, count, Aligned(count, data.CipherBlockBytes))
                    Dim input = reader.ReadBytes(readSize)
                    Try
                        If input.Length <> readSize Then Throw New EndOfStreamException("The Office workbook segment is incomplete.")
                        Dim transformed = PackageField(input, data, key, LittleEndian(segment), encrypt)
                        Try
                            destination.Write(transformed, 0, If(encrypt, transformed.Length, count))
                        Finally
                            Clear(transformed)
                        End Try
                    Finally
                        Clear(input)
                    End Try
                    segment += 1
                    size -= count
                End While
            End Using
        End Sub

        Private Shared Function PackageField(input As Byte(), data As Parameters, key As Byte(), block As Byte(), encrypt As Boolean) As Byte()
            Dim iv = TakeBytes(Hash(data.HashName, Combine(data.Salt, block)), data.CipherBlockBytes, padding:=&H36)
            Return Cipher(input, data, key, iv, encrypt)
        End Function

        Private Shared Function PasswordField(input As Byte(), data As Parameters, passwordHash As Byte(), block As Byte(), encrypt As Boolean) As Byte()
            Dim keyInput = Combine(passwordHash, block)
            Dim digest As Byte() = Nothing
            Dim key As Byte() = Nothing
            Try
                digest = Hash(data.HashName, keyInput)
                key = TakeBytes(digest, data.KeyBytes, padding:=&H36)
                Return Cipher(input, data, key, TakeBytes(data.Salt, data.CipherBlockBytes, padding:=&H36), encrypt)
            Finally
                Clear(keyInput)
                Clear(digest)
                Clear(key)
            End Try
        End Function

        Private Shared Function Cipher(input As Byte(), data As Parameters, key As Byte(), iv As Byte(), encrypt As Boolean) As Byte()
            Dim buffer = If(encrypt AndAlso input.Length Mod data.CipherBlockBytes <> 0,
                            TakeBytes(input, Aligned(input.Length, data.CipherBlockBytes)), input)
            Try
                If data.CipherName <> "AES" OrElse data.CipherChaining <> "ChainingModeCBC" Then
                    Return TransformLegacyAgileCipher(buffer, data, key, iv, encrypt)
                End If
                Using aesAlgorithm = Aes.Create()
                    aesAlgorithm.Mode = CipherMode.CBC
                    aesAlgorithm.Padding = PaddingMode.None
                    Using transform = If(encrypt, aesAlgorithm.CreateEncryptor(key, iv), aesAlgorithm.CreateDecryptor(key, iv))
                        Return transform.TransformFinalBlock(buffer, 0, buffer.Length)
                    End Using
                End Using
            Finally
                If buffer IsNot input Then Clear(buffer)
            End Try
        End Function

        Private Shared Function HashPassword(password As String, data As Parameters, iterations As Integer) As Byte()
            Dim passwordBytes = Encoding.Unicode.GetBytes(password)
            Dim initial = Combine(data.Salt, passwordBytes)
            Dim block(data.HashBytes + 3) As Byte
            Try
                Using algorithm = CreateHash(data.HashName)
                    Dim value = algorithm.ComputeHash(initial)
                    For iteration = 0 To iterations - 1
                        WriteLittleEndian(iteration, block)
                        Buffer.BlockCopy(value, 0, block, 4, value.Length)
                        Clear(value)
                        value = algorithm.ComputeHash(block)
                    Next
                    Return value
                End Using
            Finally
                Clear(block)
                Clear(initial)
                Clear(passwordBytes)
            End Try
        End Function

        Private Shared Function Hash(name As String, bytes As Byte()) As Byte()
            Using algorithm = CreateHash(name)
                Return algorithm.ComputeHash(bytes)
            End Using
        End Function

        Private Shared Function CreateHash(name As String) As HashAlgorithm
            Select Case name
#Disable Warning CA5350 ' Read existing Office Agile files with SHA-1. New files use SHA-512.
                Case "SHA1", "SHA-1" : Return SHA1.Create()
#Enable Warning CA5350
                Case "SHA256" : Return SHA256.Create()
                Case "SHA384" : Return SHA384.Create()
                Case "SHA512" : Return SHA512.Create()
                Case Else : Return New LegacyDigestHash(name)
            End Select
        End Function

        Private Shared Function CreateHmac(name As String, key As Byte()) As HMAC
            Select Case name
#Disable Warning CA5350 ' Verify integrity on existing Office Agile files with SHA-1.
                Case "SHA1", "SHA-1" : Return New HMACSHA1(key)
#Enable Warning CA5350
                Case "SHA256" : Return New HMACSHA256(key)
                Case "SHA384" : Return New HMACSHA384(key)
                Case "SHA512" : Return New HMACSHA512(key)
                Case Else : Return New LegacyDigestHmac(name, key)
            End Select
        End Function

        Private Shared Function ReadParameters(element As XElement) As Parameters
            If element Is Nothing Then Throw New InvalidDataException("Missing Office Agile Encryption parameters.")
            Dim cipher = CStr(element.Attribute("cipherAlgorithm"))
            Dim chaining = CStr(element.Attribute("cipherChaining"))
            Dim saltBytes = RequiredInt(element, "saltSize")
            Dim blockSize = RequiredInt(element, "blockSize")
            Dim keyBits = RequiredInt(element, "keyBits")
            Select Case cipher
                Case "AES"
                    If blockSize <> 16 OrElse (keyBits <> 128 AndAlso keyBits <> 192 AndAlso keyBits <> 256) Then
                        Throw New NotSupportedException("Unsupported Office Agile AES parameters.")
                    End If
                Case "RC2", "DES", "DESX", "3DES", "3DES_112"
                    Dim validKey = (cipher = "RC2" AndAlso keyBits >= 40 AndAlso keyBits <= 128 AndAlso keyBits Mod 8 = 0) OrElse
                        (cipher = "DES" AndAlso keyBits = 64) OrElse ((cipher = "3DES" OrElse cipher = "DESX") AndAlso keyBits = 192) OrElse
                        (cipher = "3DES_112" AndAlso keyBits = 128)
                    If blockSize <> 8 OrElse Not validKey Then Throw New NotSupportedException("Unsupported Office Agile legacy cipher parameters.")
                Case Else
                    Throw New NotSupportedException($"The Office Agile cipher '{cipher}' is unsupported.")
            End Select
            If chaining <> "ChainingModeCBC" AndAlso chaining <> "ChainingModeCFB" Then
                Throw New NotSupportedException("Unsupported Office Agile cipher chaining mode.")
            End If
            If saltBytes < 1 OrElse saltBytes > 65536 Then Throw New InvalidDataException("Invalid Office Agile salt size.")
            Dim name = CStr(element.Attribute("hashAlgorithm"))
            Using algorithm = CreateHash(name)
                Dim hashBytes = algorithm.HashSize \ 8
                If RequiredInt(element, "hashSize") <> hashBytes Then Throw New InvalidDataException("Invalid Office Agile hash size.")
                Return New Parameters(Decode(element, "saltValue", saltBytes), keyBits \ 8, name, hashBytes, cipher, chaining, blockSize)
            End Using
        End Function

        Private Shared Function RequiredInt(element As XElement, name As String) As Integer
            Dim result As Integer
            If Not Integer.TryParse(CStr(element?.Attribute(name)), NumberStyles.None, CultureInfo.InvariantCulture, result) Then
                Throw New InvalidDataException("Invalid Office Agile Encryption numeric parameter.")
            End If
            Return result
        End Function

        Private Shared Function Decode(element As XElement, field As String, size As Integer, Optional alternativeSize As Integer = -1) As Byte()
            Dim decoded = DecodeAgileField(element, field)
            If decoded.Length <> size AndAlso decoded.Length <> alternativeSize Then
                Throw New InvalidDataException("Invalid Office Agile Encryption field length.")
            End If
            Return decoded
        End Function

        Private Shared Function DecodeAgileField(element As XElement, field As String) As Byte()
            Dim value = CStr(element?.Attribute(field))
            If value Is Nothing Then Throw New InvalidDataException("Missing Office Agile Encryption field.")
            Try
                Return Convert.FromBase64String(value)
            Catch ex As FormatException
                Throw New InvalidDataException("Invalid Office Agile Encryption field encoding.", ex)
            End Try
        End Function

        Private Shared Function ParameterElement(name As XName, data As Parameters) As XElement
            Return New XElement(name,
                New XAttribute("saltSize", BlockBytes), New XAttribute("blockSize", BlockBytes),
                New XAttribute("keyBits", data.KeyBytes * 8), New XAttribute("hashSize", data.HashBytes),
                New XAttribute("cipherAlgorithm", "AES"), New XAttribute("cipherChaining", "ChainingModeCBC"),
                New XAttribute("hashAlgorithm", data.HashName), Base64Attribute("saltValue", data.Salt))
        End Function

        Private Shared Function Base64Attribute(name As String, data As Byte()) As XAttribute
            Return New XAttribute(name, Convert.ToBase64String(data))
        End Function

        Private Shared Function RandomBytes(count As Integer) As Byte()
            Dim bytes(count - 1) As Byte
            Using random = RandomNumberGenerator.Create()
                random.GetBytes(bytes)
            End Using
            Return bytes
        End Function

        Private Shared Function Aligned(count As Integer, Optional blockSize As Integer = BlockBytes) As Integer
            Return ((count + blockSize - 1) \ blockSize) * blockSize
        End Function

        Private Shared Function LittleEndian(value As Integer) As Byte()
            Dim bytes(3) As Byte
            WriteLittleEndian(value, bytes)
            Return bytes
        End Function

        Private Shared Sub WriteLittleEndian(value As Integer, bytes As Byte())
            For index = 0 To 3
                bytes(index) = CByte((value >> (8 * index)) And &HFF)
            Next
        End Sub

        Private Shared Function Combine(first As Byte(), second As Byte()) As Byte()
            Dim result(first.Length + second.Length - 1) As Byte
            Buffer.BlockCopy(first, 0, result, 0, first.Length)
            Buffer.BlockCopy(second, 0, result, first.Length, second.Length)
            Return result
        End Function

        Private Shared Function TakeBytes(input As Byte(), size As Integer, Optional padding As Byte = 0) As Byte()
            Dim result(size - 1) As Byte
            Buffer.BlockCopy(input, 0, result, 0, Math.Min(input.Length, size))
            For index = input.Length To size - 1
                result(index) = padding
            Next
            Return result
        End Function

        Private Shared Function EqualPrefix(expected As Byte(), actual As Byte()) As Boolean
            If actual.Length < expected.Length Then Return False
            Dim differences As Integer
            For index = 0 To expected.Length - 1
                differences = differences Or (CInt(expected(index)) Xor CInt(actual(index)))
            Next
            Return differences = 0
        End Function

        Private Shared Sub Clear(bytes As Byte())
            If bytes IsNot Nothing Then Array.Clear(bytes, 0, bytes.Length)
        End Sub

        Private NotInheritable Class Parameters
            Friend ReadOnly Salt As Byte()
            Friend ReadOnly KeyBytes As Integer
            Friend ReadOnly HashName As String
            Friend ReadOnly HashBytes As Integer
            Friend ReadOnly CipherName As String
            Friend ReadOnly CipherChaining As String
            Friend ReadOnly CipherBlockBytes As Integer

            Friend Sub New(salt As Byte(), keyBytes As Integer, hashName As String, hashBytes As Integer,
                           Optional cipherName As String = "AES", Optional cipherChaining As String = "ChainingModeCBC",
                           Optional cipherBlockBytes As Integer = BlockBytes)
                Me.Salt = salt
                Me.KeyBytes = keyBytes
                Me.HashName = hashName
                Me.HashBytes = hashBytes
                Me.CipherName = cipherName
                Me.CipherChaining = cipherChaining
                Me.CipherBlockBytes = cipherBlockBytes
            End Sub
        End Class

    End Class

End Namespace
