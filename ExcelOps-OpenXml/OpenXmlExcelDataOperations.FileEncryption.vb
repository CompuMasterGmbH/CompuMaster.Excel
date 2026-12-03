Imports System.Security.Cryptography.X509Certificates

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private _fileEncryption As OfficeFileEncryption

        ''' <summary>Gets whether subsequent saves use file encryption.</summary>
        Public ReadOnly Property FileEncryptionEnabled As Boolean
            Get
                Using LockWorkbookOperation()
                    Return _fileEncryption IsNot Nothing
                End Using
            End Get
        End Property

        ''' <summary>Sets the password used to encrypt subsequent saves.</summary>
        ''' <param name="password">A nonempty file-opening password.</param>
        ''' <remarks>This applies to full-file encryption. Workbook and worksheet protection settings are independent.</remarks>
        ''' <exception cref="ArgumentException">The password is empty or null.</exception>
        ''' <exception cref="InvalidOperationException">The workbook is closed.</exception>
        Public Overloads Sub SetFileEncryptionPassword(password As String)
            SetFileEncryptionPassword(password, OpenXmlFileEncryptionMethod.Agile)
        End Sub

        ''' <inheritdoc cref="SetFileEncryptionPassword(String)"/>
        ''' <param name="method">The encryption method to use on subsequent saves.</param>
        ''' <exception cref="ArgumentOutOfRangeException">The encryption method is undefined.</exception>
        Public Overloads Sub SetFileEncryptionPassword(password As String, method As OpenXmlFileEncryptionMethod)
            ValidateFileEncryptionMethod(method)
            If String.IsNullOrEmpty(password) Then Throw New ArgumentException("A file encryption password is required.", NameOf(password))
            Using LockWorkbookOperation()
                If IsClosed Then Throw New InvalidOperationException("No workbook is open.")
                _fileEncryption = New OfficeFileEncryption(password:=password, method:=method)
                MarkUnsaved()
            End Using
        End Sub

        ''' <summary>Disables file encryption for subsequent saves.</summary>
        ''' <exception cref="InvalidOperationException">The workbook is closed.</exception>
        Public Sub RemoveFileEncryption()
            Using LockWorkbookOperation()
                If IsClosed Then Throw New InvalidOperationException("No workbook is open.")
                If _fileEncryption IsNot Nothing Then MarkUnsaved()
                _fileEncryption = Nothing
            End Using
        End Sub

        ''' <inheritdoc cref="ExcelDataOperationsBase.SaveCopyAs(String, Boolean?, SaveOptionsForDisabledCalculationEngines)"/>
        ''' <param name="fileEncryptionPassword">A nonempty password to encrypt the copy, or <see langword="Nothing"/> to write an unencrypted copy.</param>
        ''' <remarks>The copy's password does not change the encryption settings of the current workbook.</remarks>
        ''' <exception cref="ArgumentException">The password is an empty string, or the destination is the current workbook path.</exception>
        Public Overloads Sub SaveCopyAs(filePath As String, recalculateWorkbook As Boolean?,
                                       cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines, fileEncryptionPassword As String)
            SaveCopyAs(filePath, recalculateWorkbook, cachedCalculationsOption, fileEncryptionPassword, OpenXmlFileEncryptionMethod.Agile)
        End Sub

        ''' <inheritdoc cref="SaveCopyAs(String, Boolean?, SaveOptionsForDisabledCalculationEngines, String)"/>
        ''' <param name="method">The encryption method to use for a password-protected copy.</param>
        ''' <exception cref="ArgumentOutOfRangeException">The encryption method is undefined.</exception>
        Public Overloads Sub SaveCopyAs(filePath As String, recalculateWorkbook As Boolean?,
                                       cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines, fileEncryptionPassword As String,
                                       method As OpenXmlFileEncryptionMethod)
            ValidateFileEncryptionMethod(method)
            If fileEncryptionPassword IsNot Nothing AndAlso fileEncryptionPassword.Length = 0 Then
                Throw New ArgumentException("Use a nonempty password or Nothing for an unencrypted copy.", NameOf(fileEncryptionPassword))
            End If
            Using LockWorkbookOperation()
                Dim encryption = If(fileEncryptionPassword Is Nothing, Nothing, New OfficeFileEncryption(password:=fileEncryptionPassword, method:=method))
                SaveCopyWithEncryption(filePath, recalculateWorkbook, cachedCalculationsOption, encryption, requireSeparatePath:=True)
            End Using
        End Sub

        ''' <summary>Uses the recipient certificate for subsequent Agile-encrypted saves.</summary>
        ''' <param name="recipient">An X.509 certificate containing an RSA public key.</param>
        ''' <remarks>The engine stores only the public certificate. Existing encryption recipients are replaced.</remarks>
        ''' <exception cref="ArgumentNullException">The recipient is null.</exception>
        ''' <exception cref="ArgumentException">The recipient does not contain a suitable RSA public key.</exception>
        ''' <exception cref="InvalidOperationException">The workbook is closed.</exception>
        Public Sub SetFileEncryptionCertificate(recipient As X509Certificate2)
            If recipient Is Nothing Then Throw New ArgumentNullException(NameOf(recipient))
            Using rsa = recipient.GetRSAPublicKey()
                If rsa Is Nothing OrElse rsa.KeySize < 2048 Then Throw New ArgumentException("An RSA recipient certificate of at least 2048 bits is required.", NameOf(recipient))
            End Using
            Using LockWorkbookOperation()
                If IsClosed Then Throw New InvalidOperationException("No workbook is open.")
                _fileEncryption = New OfficeFileEncryption(certificate:=recipient.RawData)
                MarkUnsaved()
            End Using
        End Sub

        ''' <summary>Uses an application-supplied Office extensible encryption provider for subsequent saves.</summary>
        ''' <param name="provider">A trusted provider that writes Office compound containers for its registered identifier.</param>
        ''' <exception cref="ArgumentNullException">The provider is null.</exception>
        ''' <exception cref="ArgumentException">The provider identifier is empty.</exception>
        ''' <exception cref="InvalidOperationException">The workbook is closed.</exception>
        Public Sub SetFileEncryptionProvider(provider As IOpenXmlExtensibleEncryptionProvider)
            If provider Is Nothing Then Throw New ArgumentNullException(NameOf(provider))
            If provider.ProviderId = Guid.Empty Then Throw New ArgumentException("An Office encryption provider identifier is required.", NameOf(provider))
            Using LockWorkbookOperation()
                If IsClosed Then Throw New InvalidOperationException("No workbook is open.")
                _fileEncryption = New OfficeFileEncryption(provider:=provider)
                MarkUnsaved()
            End Using
        End Sub

        Private Shared Sub ValidateFileEncryptionMethod(method As OpenXmlFileEncryptionMethod)
            If Not [Enum].IsDefined(GetType(OpenXmlFileEncryptionMethod), method) Then Throw New ArgumentOutOfRangeException(NameOf(method))
        End Sub

    End Class

End Namespace
