Imports System.Globalization
Imports System.IO
Imports System.Security.Cryptography
Imports System.Text
Imports System.Xml
Imports System.Xml.Linq
Imports OpenMcdf

Namespace ExcelOps

    ' MS-OFFCRYPTO 2.3.4.10 through 2.3.4.15.
    Friend NotInheritable Class OfficeAgileEncryption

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

        Friend Shared Function OpenPackage(source As MemoryStream, password As String, filePath As String,
                                           limits As OpenXmlPackageLoadLimits) As MemoryStream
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
                        If reader.ReadUInt16() <> Version OrElse reader.ReadUInt16() <> Version Then
                            Throw New NotSupportedException("The Open XML engine supports Office password-based Agile Encryption.")
                        End If
                        If reader.ReadUInt32() <> AgileFlags Then Throw New InvalidDataException("Invalid Office Agile Encryption header.")
                    End Using
                    If String.IsNullOrEmpty(password) Then
                        Throw New FilePasswordProtectedMismatchException(filePath, New CryptographicException("An opening password is required."))
                    End If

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
                    Dim passwordKey = encryptors?.Elements(EncryptionNamespace + "keyEncryptor").
                        FirstOrDefault(Function(item) CStr(item.Attribute("uri")) = PasswordNamespace.NamespaceName)?.
                        Element(PasswordNamespace + "encryptedKey")
                    If passwordKey Is Nothing Then Throw New NotSupportedException("A password-based Office Agile key encryptor is required.")
                    Dim spinCount = RequiredInt(passwordKey, "spinCount")
                    If spinCount < 0 OrElse spinCount > limits.MaxPasswordHashIterations Then
                        Throw New InvalidDataException("The Office password hash iteration count exceeds the configured limit.")
                    End If
                    Dim passwordData = ReadParameters(passwordKey)

                    Dim encryptedPackage As CfbStream = Nothing
                    If Not root.TryOpenStream(PackageStreamName, encryptedPackage) Then
                        Throw New InvalidDataException("The Office container is missing its encrypted package stream.")
                    End If
                    Using encryptedPackage
                        If encryptedPackage.Length > input.Length Then Throw New InvalidDataException("Invalid encrypted Office package stream size.")
                        Dim size As Long
                        Using reader As New BinaryReader(encryptedPackage, Encoding.UTF8, leaveOpen:=True)
                            size = reader.ReadInt64()
                        End Using
                        If size <= 0 OrElse size > limits.MaxInputBytes OrElse size > Integer.MaxValue Then
                            Throw New InvalidDataException("The decrypted Office workbook exceeds the configured input size limit or has an invalid size.")
                        End If
                        If encryptedPackage.Length <> 8L + ((size + BlockBytes - 1) \ BlockBytes) * BlockBytes Then
                            Throw New InvalidDataException("The Office encrypted package stream length does not match its declared size.")
                        End If

                        Dim passwordHash = HashPassword(password, passwordData, spinCount)
                        Dim key As Byte() = Nothing
                        Try
                            VerifyPassword(passwordKey, passwordData, passwordHash, filePath)
                            key = PasswordField(Decode(passwordKey, "encryptedKeyValue", Aligned(keyData.KeyBytes)),
                                                passwordData, passwordHash, PackageKeyBlock, encrypt:=False)
                            If key.Length <> keyData.KeyBytes Then
                                Dim padded = key
                                key = TakeBytes(padded, keyData.KeyBytes)
                                Clear(padded)
                            End If
                            VerifyIntegrity(encryptedPackage, integrity, keyData, key)
                            encryptedPackage.Position = 8
                            Dim plaintext As New MemoryStream(CInt(size))
                            Try
                                TransformPackage(encryptedPackage, plaintext, size, keyData, key, encrypt:=False)
                                plaintext.Position = 0
                                Return plaintext
                            Catch
                                Clear(plaintext.GetBuffer())
                                plaintext.Dispose()
                                Throw
                            End Try
                        Finally
                            Clear(passwordHash)
                            Clear(key)
                        End Try
                    End Using
                End Using
            End Using
        End Function

        Friend Shared Sub WritePackage(plaintext As Stream, destination As Stream, password As String)
            Dim packageData As New Parameters(RandomBytes(BlockBytes), 32, "SHA512", 64)
            Dim passwordData As New Parameters(RandomBytes(BlockBytes), 32, "SHA512", 64)
            Dim key = RandomBytes(packageData.KeyBytes)
            Dim integrityKey = RandomBytes(packageData.HashBytes)
            Dim verifier = RandomBytes(BlockBytes)
            Dim passwordHash As Byte() = Nothing

            Try
                passwordHash = HashPassword(password, passwordData, WriteIterations)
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

                    Dim keyNode = ParameterElement(PasswordNamespace + "encryptedKey", passwordData)
                    keyNode.Add(New XAttribute("spinCount", WriteIterations),
                                Base64Attribute("encryptedVerifierHashInput", PasswordField(verifier, passwordData, passwordHash, VerifierInputBlock, encrypt:=True)),
                                Base64Attribute("encryptedVerifierHashValue", PasswordField(Hash(passwordData.HashName, verifier), passwordData, passwordHash, VerifierHashBlock, encrypt:=True)),
                                Base64Attribute("encryptedKeyValue", PasswordField(key, passwordData, passwordHash, PackageKeyBlock, encrypt:=True)))
                    Dim integrity = New XElement(EncryptionNamespace + "dataIntegrity",
                        Base64Attribute("encryptedHmacKey", PackageField(integrityKey, packageData, key, IntegrityKeyBlock, encrypt:=True)),
                        Base64Attribute("encryptedHmacValue", PackageField(tag, packageData, key, IntegrityValueBlock, encrypt:=True)))
                    Dim xml = New XDocument(New XElement(EncryptionNamespace + "encryption",
                        New XAttribute(XNamespace.Xmlns + "p", PasswordNamespace.NamespaceName),
                        ParameterElement(EncryptionNamespace + "keyData", packageData), integrity,
                        New XElement(EncryptionNamespace + "keyEncryptors",
                            New XElement(EncryptionNamespace + "keyEncryptor", New XAttribute("uri", PasswordNamespace.NamespaceName), keyNode))))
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
            Dim verifier = PasswordField(Decode(element, "encryptedVerifierHashInput", BlockBytes), data, passwordHash, VerifierInputBlock, encrypt:=False)
            Dim expected = PasswordField(Decode(element, "encryptedVerifierHashValue", Aligned(data.HashBytes)), data, passwordHash, VerifierHashBlock, encrypt:=False)
            Try
                If Not EqualPrefix(Hash(data.HashName, verifier), expected) Then
                    Throw New FilePasswordProtectedMismatchException(filePath, New CryptographicException("The opening password is incorrect."))
                End If
            Finally
                Clear(verifier)
                Clear(expected)
            End Try
        End Sub

        Private Shared Sub VerifyIntegrity(package As CfbStream, integrity As XElement, data As Parameters, key As Byte())
            ' Office uses a hash-sized HMAC key. Accept the salt-sized key described by MS-OFFCRYPTO too.
            Dim encryptedKey = Decode(integrity, "encryptedHmacKey", Aligned(data.HashBytes), BlockBytes)
            Dim macKey = PackageField(encryptedKey, data, key, IntegrityKeyBlock, encrypt:=False)
            Dim expected = PackageField(Decode(integrity, "encryptedHmacValue", Aligned(data.HashBytes)), data, key, IntegrityValueBlock, encrypt:=False)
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
                    Dim readSize = If(encrypt, count, Aligned(count))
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
            Dim iv = TakeBytes(Hash(data.HashName, Combine(data.Salt, block)), BlockBytes)
            Return Cipher(input, key, iv, encrypt)
        End Function

        Private Shared Function PasswordField(input As Byte(), data As Parameters, passwordHash As Byte(), block As Byte(), encrypt As Boolean) As Byte()
            Dim keyInput = Combine(passwordHash, block)
            Dim digest As Byte() = Nothing
            Dim key As Byte() = Nothing
            Try
                digest = Hash(data.HashName, keyInput)
                key = TakeBytes(digest, data.KeyBytes, padding:=&H36)
                Return Cipher(input, key, data.Salt, encrypt)
            Finally
                Clear(keyInput)
                Clear(digest)
                Clear(key)
            End Try
        End Function

        Private Shared Function Cipher(input As Byte(), key As Byte(), iv As Byte(), encrypt As Boolean) As Byte()
            Dim buffer = If(encrypt AndAlso input.Length Mod BlockBytes <> 0, TakeBytes(input, Aligned(input.Length)), input)
            Try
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
                Case "SHA1" : Return SHA1.Create()
#Enable Warning CA5350
                Case "SHA256" : Return SHA256.Create()
                Case "SHA384" : Return SHA384.Create()
                Case "SHA512" : Return SHA512.Create()
                Case Else : Throw New NotSupportedException("Unsupported Office Agile hash algorithm.")
            End Select
        End Function

        Private Shared Function CreateHmac(name As String, key As Byte()) As HMAC
            Select Case name
#Disable Warning CA5350 ' Verify integrity on existing Office Agile files with SHA-1.
                Case "SHA1" : Return New HMACSHA1(key)
#Enable Warning CA5350
                Case "SHA256" : Return New HMACSHA256(key)
                Case "SHA384" : Return New HMACSHA384(key)
                Case "SHA512" : Return New HMACSHA512(key)
                Case Else : Throw New NotSupportedException("Unsupported Office Agile integrity algorithm.")
            End Select
        End Function

        Private Shared Function ReadParameters(element As XElement) As Parameters
            If element Is Nothing Then Throw New InvalidDataException("Missing Office Agile Encryption parameters.")
            If CStr(element.Attribute("cipherAlgorithm")) <> "AES" OrElse
               CStr(element.Attribute("cipherChaining")) <> "ChainingModeCBC" OrElse
               RequiredInt(element, "saltSize") <> BlockBytes OrElse RequiredInt(element, "blockSize") <> BlockBytes Then
                Throw New NotSupportedException("Only Office Agile AES-CBC with 16-byte salts is supported.")
            End If
            Dim keyBits = RequiredInt(element, "keyBits")
            If keyBits <> 128 AndAlso keyBits <> 192 AndAlso keyBits <> 256 Then
                Throw New NotSupportedException("Unsupported Office Agile AES key size.")
            End If
            Dim name = CStr(element.Attribute("hashAlgorithm"))
            Using algorithm = CreateHash(name)
                Dim hashBytes = algorithm.HashSize \ 8
                If RequiredInt(element, "hashSize") <> hashBytes Then Throw New InvalidDataException("Invalid Office Agile hash size.")
                Return New Parameters(Decode(element, "saltValue", BlockBytes), keyBits \ 8, name, hashBytes)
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
            Dim value = CStr(element?.Attribute(field))
            If value Is Nothing Then Throw New InvalidDataException("Missing Office Agile Encryption field.")
            Dim decoded As Byte()
            Try
                decoded = Convert.FromBase64String(value)
            Catch ex As FormatException
                Throw New InvalidDataException("Invalid Office Agile Encryption field encoding.", ex)
            End Try
            If decoded.Length <> size AndAlso decoded.Length <> alternativeSize Then
                Throw New InvalidDataException("Invalid Office Agile Encryption field length.")
            End If
            Return decoded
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

        Private Shared Function Aligned(count As Integer) As Integer
            Return ((count + BlockBytes - 1) \ BlockBytes) * BlockBytes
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

            Friend Sub New(salt As Byte(), keyBytes As Integer, hashName As String, hashBytes As Integer)
                Me.Salt = salt
                Me.KeyBytes = keyBytes
                Me.HashName = hashName
                Me.HashBytes = hashBytes
            End Sub
        End Class

    End Class

End Namespace
