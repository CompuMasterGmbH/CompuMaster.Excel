Imports System.Security.Cryptography
Imports Org.BouncyCastle.Crypto
Imports Org.BouncyCastle.Crypto.Engines
Imports LegacyMac = Org.BouncyCastle.Crypto.Macs.HMac
Imports Org.BouncyCastle.Crypto.Parameters
Imports Org.BouncyCastle.Security

Namespace ExcelOps

    Partial Friend NotInheritable Class OfficePackageEncryption

        Private Shared Function TransformLegacyAgileCipher(input As Byte(), data As Parameters, key As Byte(),
                                                           iv As Byte(), encrypt As Boolean) As Byte()
            If data.CipherName = "DESX" Then
                Return TransformDesX(input, key, iv, data.CipherChaining = "ChainingModeCFB", encrypt)
            End If
            Dim name = If(data.CipherName = "3DES" OrElse data.CipherName = "3DES_112", "DESEDE", data.CipherName)
            Dim mode = If(data.CipherChaining = "ChainingModeCFB", "CFB8", "CBC")
            Dim cipher = CipherUtilities.GetCipher(name & "/" & mode & "/NoPadding")
            Dim keyParameter As KeyParameter = If(name = "RC2", New RC2Parameters(key, key.Length * 8), New KeyParameter(key))
            cipher.Init(encrypt, New ParametersWithIV(keyParameter, iv))
            Return cipher.DoFinal(input)
        End Function

        Private Shared Function TransformDesX(input As Byte(), key As Byte(), iv As Byte(), feedback As Boolean, encrypt As Boolean) As Byte()
            Const blockSize As Integer = 8
            Dim direction = feedback OrElse encrypt
            Dim inputWhitening = If(direction, blockSize, 2 * blockSize)
            Dim outputWhitening = If(direction, 2 * blockSize, blockSize)
            Dim desKey = TakeBytes(key, blockSize)
            Dim feedbackRegister = TakeBytes(iv, blockSize)
            Dim block(blockSize - 1) As Byte
            Dim result(input.Length - 1) As Byte
            Try
                Dim des As New DesEngine()
                des.Init(direction, New KeyParameter(desKey))
                Dim stepSize = If(feedback, 1, blockSize)
                For offset = 0 To input.Length - 1 Step stepSize
                    For index = 0 To blockSize - 1
                        Dim value = If(feedback, feedbackRegister(index), input(offset + index))
                        If Not feedback AndAlso encrypt Then value = value Xor feedbackRegister(index)
                        block(index) = value Xor key(inputWhitening + index)
                    Next
                    des.ProcessBlock(block, 0, block, 0)
                    If feedback Then
                        result(offset) = input(offset) Xor block(0) Xor key(outputWhitening)
                        Buffer.BlockCopy(feedbackRegister, 1, feedbackRegister, 0, blockSize - 1)
                        feedbackRegister(blockSize - 1) = If(encrypt, result(offset), input(offset))
                    Else
                        For index = 0 To blockSize - 1
                            Dim value = block(index) Xor key(outputWhitening + index)
                            If Not encrypt Then value = value Xor feedbackRegister(index)
                            result(offset + index) = value
                            feedbackRegister(index) = If(encrypt, value, input(offset + index))
                        Next
                    End If
                Next
                Return result
            Finally
                Clear(desKey)
                Clear(feedbackRegister)
                Clear(block)
            End Try
        End Function

        Private Shared Function CreateLegacyDigest(name As String) As IDigest
            Select Case name
                Case "MD2", "MD4", "MD5", "RIPEMD128", "RIPEMD160", "RIPEMD-128", "RIPEMD-160", "WHIRLPOOL", "SHA224", "SHA-224"
                    Return DigestUtilities.GetDigest(name.Replace("-", ""))
                Case Else
                    Throw New NotSupportedException($"The Office Agile hash algorithm '{name}' is unsupported.")
            End Select
        End Function

        Private NotInheritable Class LegacyDigestHash
            Inherits HashAlgorithm

            Private ReadOnly _digest As IDigest

            Friend Sub New(name As String)
                _digest = CreateLegacyDigest(name)
                HashSizeValue = _digest.GetDigestSize() * 8
            End Sub

            ''' <inheritdoc/>
            Public Overrides Sub Initialize()
                _digest.Reset()
            End Sub

            ''' <inheritdoc/>
            Protected Overrides Sub HashCore(input As Byte(), start As Integer, length As Integer)
                _digest.BlockUpdate(input, start, length)
            End Sub

            ''' <inheritdoc/>
            Protected Overrides Function HashFinal() As Byte()
                Dim result(_digest.GetDigestSize() - 1) As Byte
                _digest.DoFinal(result, 0)
                Return result
            End Function
        End Class

        Private NotInheritable Class LegacyDigestHmac
            Inherits HMAC

            Private ReadOnly _mac As LegacyMac

            Friend Sub New(name As String, key As Byte())
                _mac = New LegacyMac(CreateLegacyDigest(name))
                _mac.Init(New KeyParameter(key))
                HashSizeValue = _mac.GetMacSize() * 8
            End Sub

            ''' <inheritdoc/>
            Public Overrides Sub Initialize()
                _mac.Reset()
            End Sub

            ''' <inheritdoc/>
            Protected Overrides Sub HashCore(input As Byte(), start As Integer, length As Integer)
                _mac.BlockUpdate(input, start, length)
            End Sub

            ''' <inheritdoc/>
            Protected Overrides Function HashFinal() As Byte()
                Dim result(_mac.GetMacSize() - 1) As Byte
                _mac.DoFinal(result, 0)
                Return result
            End Function
        End Class

    End Class

End Namespace
