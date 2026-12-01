Imports System.IO
Imports System.Security.Cryptography
Imports System.Text
Imports OpenMcdf

Namespace ExcelOps

    ' MS-OFFCRYPTO 2.3.4.4 through 2.3.4.9.
    Partial Friend NotInheritable Class OfficePackageEncryption

        Private Const StandardFlags As UInteger = &H24UI
        Private Const StandardIterations As Integer = 50000
        Private Const StandardHashBytes As Integer = 20
        Private Const StandardProvider As String = "Microsoft Enhanced RSA and AES Cryptographic Provider"

        Friend Shared Sub WritePackage(plaintext As Stream, destination As Stream, encryption As OfficeFileEncryption)
            If encryption.RequiresExplicitRecipients Then
                Throw New NotSupportedException("This Office workbook has multiple encryption recipients. Explicitly select the encryption or recipients for the output before saving.")
            End If
            If encryption.Provider IsNot Nothing Then
                WriteExtensiblePackage(plaintext, destination, encryption.Provider)
            ElseIf encryption.Method = OpenXmlFileEncryptionMethod.Agile Then
                WriteAgilePackage(plaintext, destination, encryption)
            Else
                WriteStandardPackage(plaintext, destination, encryption.Password, CInt(encryption.Method))
            End If
        End Sub

        Private Shared Sub RequireOpeningPassword(password As String, filePath As String)
            If String.IsNullOrEmpty(password) Then
                Throw New FilePasswordProtectedMismatchException(filePath, New CryptographicException("An opening password is required."))
            End If
        End Sub

        Private Shared Function OpenEncryptedPackageStream(root As RootStorage) As CfbStream
            Dim package As CfbStream = Nothing
            If Not root.TryOpenStream(PackageStreamName, package) Then
                Throw New InvalidDataException("The Office container is missing its encrypted package stream.")
            End If
            Return package
        End Function

        Private Shared Function ReadPackageSize(package As CfbStream, inputLength As Long, limits As OpenXmlPackageLoadLimits,
                                                Optional blockSize As Integer = BlockBytes) As Long
            If package.Length > inputLength Then Throw New InvalidDataException("Invalid encrypted Office package stream size.")
            Dim size As Long
            Using reader As New BinaryReader(package, Encoding.UTF8, leaveOpen:=True)
                size = reader.ReadInt64()
            End Using
            If size <= 0 OrElse size > limits.MaxInputBytes OrElse size > Integer.MaxValue Then
                Throw New InvalidDataException("The decrypted Office workbook exceeds the configured input size limit or has an invalid size.")
            End If
            If package.Length <> 8L + ((size + blockSize - 1) \ blockSize) * blockSize Then
                Throw New InvalidDataException("The Office encrypted package stream length does not match its declared size.")
            End If
            Return size
        End Function

        Private Shared Function OpenStandardPackage(root As RootStorage, reader As BinaryReader, inputLength As Long, password As String,
                                                    filePath As String, limits As OpenXmlPackageLoadLimits,
                                                    ByRef method As OpenXmlFileEncryptionMethod) As MemoryStream
            Dim flags = reader.ReadUInt32()
            If (flags And &H10UI) <> 0UI Then Throw New NotSupportedException("An external Office encryption provider is required.")
            Dim headerSize = reader.ReadUInt32()
            Dim headerEnd = reader.BaseStream.Position + headerSize
            If headerSize < 32UI OrElse headerEnd > reader.BaseStream.Length - 72L Then
                Throw New InvalidDataException("Invalid Office Standard Encryption header size.")
            End If
            If flags <> StandardFlags OrElse reader.ReadUInt32() <> flags OrElse reader.ReadUInt32() <> 0UI Then
                Throw New InvalidDataException("Invalid Office Standard Encryption flags.")
            End If
            Dim algorithm = reader.ReadUInt32()
            Dim hashAlgorithm = reader.ReadUInt32()
            Dim keyBits = reader.ReadUInt32()
            If hashAlgorithm <> &H8004UI OrElse (keyBits <> 128UI AndAlso keyBits <> 192UI AndAlso keyBits <> 256UI) OrElse
                algorithm <> StandardAlgorithm(CInt(keyBits)) Then
                Throw New NotSupportedException("Office Standard Encryption requires AES with SHA-1.")
            End If
            reader.BaseStream.Position = headerEnd
            If reader.ReadUInt32() <> BlockBytes Then Throw New InvalidDataException("Invalid Office Standard Encryption salt size.")
            Dim salt = reader.ReadBytes(BlockBytes)
            Dim encryptedVerifier = reader.ReadBytes(BlockBytes)
            If reader.ReadUInt32() <> StandardHashBytes Then Throw New InvalidDataException("Invalid Office Standard Encryption verifier hash size.")
            Dim encryptedHash = reader.ReadBytes(Aligned(StandardHashBytes))

            RequireOpeningPassword(password, filePath)
            If limits.MaxPasswordHashIterations < StandardIterations Then
                Throw New InvalidDataException("The Office password hash iteration count exceeds the configured limit.")
            End If
            Using package = OpenEncryptedPackageStream(root)
                Dim size = ReadPackageSize(package, inputLength, limits)
                Dim key = DeriveStandardKey(password, salt, CInt(keyBits) \ 8)
                Try
                    Using aes = CreateStandardCipher(key), verifierCipher = aes.CreateDecryptor()
                        Dim verifier = verifierCipher.TransformFinalBlock(encryptedVerifier, 0, encryptedVerifier.Length)
                        Dim verifierHash = verifierCipher.TransformFinalBlock(encryptedHash, 0, encryptedHash.Length)
                        Try
                            If Not EqualPrefix(Hash("SHA1", verifier), verifierHash) Then
                                Throw New FilePasswordProtectedMismatchException(filePath, New CryptographicException("The opening password is incorrect."))
                            End If
                        Finally
                            Clear(verifier)
                            Clear(verifierHash)
                        End Try
                        Using decipher = aes.CreateDecryptor(),
                              plaintext As New CryptoStream(package, decipher, CryptoStreamMode.Read)
                            Dim result As New MemoryStream(CInt(size))
                            Try
                                Dim buffer(SegmentBytes - 1) As Byte
                                Try
                                    While size > 0
                                        Dim count = plaintext.Read(buffer, 0, CInt(Math.Min(size, buffer.Length)))
                                        If count = 0 Then Throw New EndOfStreamException("The Office workbook segment is incomplete.")
                                        result.Write(buffer, 0, count)
                                        size -= count
                                    End While
                                Finally
                                    Clear(buffer)
                                End Try
                                result.Position = 0
                                method = CType(keyBits, OpenXmlFileEncryptionMethod)
                                Return result
                            Catch
                                Clear(result.GetBuffer())
                                result.Dispose()
                                Throw
                            End Try
                        End Using
                    End Using
                Finally
                    Clear(key)
                End Try
            End Using
        End Function

        Private Shared Sub WriteStandardPackage(plaintext As Stream, destination As Stream, password As String, keyBits As Integer)
            Dim salt = RandomBytes(BlockBytes)
            Dim verifier = RandomBytes(BlockBytes)
            Dim key = DeriveStandardKey(password, salt, keyBits \ 8)
            Try
                Using aes = CreateStandardCipher(key), root = RootStorage.Create(destination, OpenMcdf.Version.V3, StorageModeFlags.LeaveOpen)
                    Using verifierCipher = aes.CreateEncryptor(), info = root.CreateStream("EncryptionInfo"),
                          writer As New BinaryWriter(info, Encoding.UTF8, leaveOpen:=True)
                        Dim provider = Encoding.Unicode.GetBytes(StandardProvider & ChrW(0))
                        writer.Write(4US)
                        writer.Write(2US)
                        writer.Write(StandardFlags)
                        writer.Write(CUInt(32 + provider.Length))
                        writer.Write(StandardFlags)
                        writer.Write(0UI)
                        writer.Write(StandardAlgorithm(keyBits))
                        writer.Write(&H8004UI)
                        writer.Write(CUInt(keyBits))
                        writer.Write(&H18UI)
                        writer.Write(0UL)
                        writer.Write(provider)
                        writer.Write(CUInt(BlockBytes))
                        writer.Write(salt)
                        writer.Write(verifierCipher.TransformFinalBlock(verifier, 0, verifier.Length))
                        writer.Write(CUInt(StandardHashBytes))
                        Dim verifierHash = TakeBytes(Hash("SHA1", verifier), Aligned(StandardHashBytes))
                        Try
                            writer.Write(verifierCipher.TransformFinalBlock(verifierHash, 0, verifierHash.Length))
                        Finally
                            Clear(verifierHash)
                        End Try
                    End Using
                    Using package = root.CreateStream(PackageStreamName)
                        Using writer As New BinaryWriter(package, Encoding.UTF8, leaveOpen:=True)
                            writer.Write(plaintext.Length)
                        End Using
                        aes.Padding = PaddingMode.Zeros
                        Using encryptor = aes.CreateEncryptor(), encrypted As New CryptoStream(package, encryptor, CryptoStreamMode.Write)
                            plaintext.Position = 0
                            plaintext.CopyTo(encrypted)
                        End Using
                    End Using
                    OfficeEncryptionDataSpaces.Write(root)
                End Using
            Finally
                Clear(verifier)
                Clear(key)
            End Try
        End Sub

        Private Shared Function StandardAlgorithm(keyBits As Integer) As UInteger
            Return &H660EUI + CUInt((keyBits - 128) \ 64)
        End Function

        Private Shared Function CreateStandardCipher(key As Byte()) As Aes
            Dim cipher = Aes.Create()
#Disable Warning CA5358 ' ECMA-376 Standard Encryption requires ECB.
            cipher.Mode = CipherMode.ECB
#Enable Warning CA5358
            cipher.Padding = PaddingMode.None
            cipher.Key = key
            Return cipher
        End Function

        Private Shared Function DeriveStandardKey(password As String, salt As Byte(), keyBytes As Integer) As Byte()
            Dim iterated = HashPassword(password, New Parameters(salt, keyBytes, "SHA1", StandardHashBytes), StandardIterations)
            Dim finalInput = TakeBytes(iterated, StandardHashBytes + 4)
            Clear(iterated)
            Dim finalHash = Hash("SHA1", finalInput)
            Clear(finalInput)
            Dim padded(63) As Byte
            Dim hashes(2 * StandardHashBytes - 1) As Byte
            Try
                For part = 0 To 1
                    Dim mask As Byte = If(part = 0, CByte(&H36), CByte(&H5C))
                    For index = 0 To padded.Length - 1
                        padded(index) = If(index < finalHash.Length, mask Xor finalHash(index), mask)
                    Next
                    Dim hashPart = Hash("SHA1", padded)
                    Buffer.BlockCopy(hashPart, 0, hashes, part * StandardHashBytes, StandardHashBytes)
                    Clear(hashPart)
                Next
                Return TakeBytes(hashes, keyBytes)
            Finally
                Clear(finalHash)
                Clear(padded)
                Clear(hashes)
            End Try
        End Function

    End Class

End Namespace
