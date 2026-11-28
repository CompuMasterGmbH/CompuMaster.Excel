Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Xml.Linq
Imports OpenMcdf

Namespace ExcelOps

    Partial Friend NotInheritable Class OfficePackageEncryption

        Private Const ExtensibleFlags As UInteger = &H10UI

        Private Shared Function OpenExtensiblePackage(input As Stream, root As RootStorage, reader As BinaryReader,
                                                      limits As OpenXmlPackageLoadLimits, provider As IOpenXmlExtensibleEncryptionProvider) As MemoryStream
            Dim identifier = ReadExtensibleProviderId(reader, limits.MaxEncryptionInfoBytes)
            If provider Is Nothing OrElse identifier <> provider.ProviderId Then
                Throw New NotSupportedException($"Office extensible encryption requires an explicitly configured provider for {identifier:B}.")
            End If
            Using package = OpenEncryptedPackageStream(root)
                If package.Length <= 8 OrElse package.Length > input.Length Then Throw New InvalidDataException("Invalid extensible Office package size.")
            End Using
            input.Position = 0
            Using decrypted = provider.Decrypt(input, limits.MaxInputBytes)
                If decrypted Is Nothing OrElse Not decrypted.CanRead OrElse decrypted Is input Then
                    Throw New InvalidDataException("The Office extensible encryption provider did not return a readable plaintext package.")
                End If
                Dim snapshot As New MemoryStream()
                Try
                    Dim buffer(32767) As Byte
                    Try
                        Do
                            Dim remaining = limits.MaxInputBytes - snapshot.Length
                            Dim request = CInt(Math.Min(buffer.Length, remaining))
                            If request < buffer.Length Then request += 1
                            Dim count = decrypted.Read(buffer, 0, request)
                            If count = 0 Then Exit Do
                            If count > remaining Then Throw New InvalidDataException("The decrypted Office package exceeds the configured input size limit.")
                            snapshot.Write(buffer, 0, count)
                        Loop
                    Finally
                        Clear(buffer)
                    End Try
                    snapshot.Position = 0
                    Return snapshot
                Catch
                    Clear(snapshot.GetBuffer())
                    snapshot.Dispose()
                    Throw
                End Try
            End Using
        End Function

        Private Shared Sub WriteExtensiblePackage(plaintext As Stream, destination As Stream, provider As IOpenXmlExtensibleEncryptionProvider)
            plaintext.Position = 0
            provider.Encrypt(plaintext, destination)
            destination.Flush()
            destination.Position = 0
            Using root = RootStorage.Open(destination, StorageModeFlags.LeaveOpen Or StorageModeFlags.StrictValidation)
                Using info = root.OpenStream("EncryptionInfo"), reader As New BinaryReader(info, Encoding.UTF8, leaveOpen:=True)
                    Dim major = reader.ReadUInt16()
                    If (major <> 3US AndAlso major <> 4US) OrElse reader.ReadUInt16() <> 3US OrElse ReadExtensibleProviderId(reader, OpenXmlPackageLoadLimits.Default.MaxEncryptionInfoBytes) <> provider.ProviderId Then
                        Throw New InvalidDataException("The provider did not write the expected Office extensible encryption header.")
                    End If
                End Using
                Using package = OpenEncryptedPackageStream(root)
                    If package.Length <= 8 OrElse package.Length > destination.Length Then Throw New InvalidDataException("Invalid extensible Office package size.")
                End Using
            End Using
        End Sub

        Private Shared Function ReadExtensibleProviderId(reader As BinaryReader, maximumMetadataBytes As Long) As Guid
            If reader.BaseStream.Length > maximumMetadataBytes Then Throw New InvalidDataException("The Office encryption metadata exceeds the configured size limit.")
            Dim outerFlags = reader.ReadUInt32()
            Dim headerSize = reader.ReadUInt32()
            Const fixedFields As Integer = 32
            Const providerNameMaxBytes As Integer = 128
            If outerFlags <> ExtensibleFlags OrElse headerSize <= fixedFields OrElse headerSize > fixedFields + providerNameMaxBytes OrElse
                headerSize > reader.BaseStream.Length - reader.BaseStream.Position OrElse reader.ReadUInt32() <> ExtensibleFlags Then
                Throw New InvalidDataException("Invalid Office extensible encryption header.")
            End If
            reader.BaseStream.Position += fixedFields - 4
            Dim providerName = Encoding.Unicode.GetString(reader.ReadBytes(CInt(headerSize) - fixedFields)).TrimEnd(ChrW(0))
            Dim identifier As Guid
            If Not Guid.TryParse(providerName, identifier) OrElse identifier = Guid.Empty Then Throw New InvalidDataException("Invalid Office encryption provider identifier.")
            Dim settings As New XmlReaderSettings With {.DtdProcessing = DtdProcessing.Prohibit, .XmlResolver = Nothing,
                .MaxCharactersInDocument = maximumMetadataBytes}
            Dim office As XNamespace = "urn:schemas-microsoft-com:office:office"
            Using xml = XmlReader.Create(reader.BaseStream, settings)
                xml.MoveToContent()
                Using subtree = xml.ReadSubtree()
                    Dim data = XElement.Load(subtree)
                    Dim provider = data.Element(office + "EncryptionProvider")
                    Dim declared As Guid
                    If data.Name <> office + "EncryptionData" OrElse Not Guid.TryParse(CStr(provider?.Attribute("Id")), declared) OrElse declared <> identifier Then
                        Throw New InvalidDataException("The Office encryption provider identifiers do not match.")
                    End If
                End Using
            End Using
            Return identifier
        End Function

    End Class

End Namespace
