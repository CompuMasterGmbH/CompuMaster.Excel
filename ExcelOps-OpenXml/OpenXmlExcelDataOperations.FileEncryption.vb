Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private _fileEncryptionPassword As String

        ''' <summary>Gets whether subsequent saves use file encryption.</summary>
        Public ReadOnly Property FileEncryptionEnabled As Boolean
            Get
                SyncLock WorkbookSaveLock
                    Return _fileEncryptionPassword IsNot Nothing
                End SyncLock
            End Get
        End Property

        ''' <summary>Sets the password used to encrypt subsequent saves.</summary>
        ''' <param name="password">A nonempty file-opening password.</param>
        ''' <remarks>This applies to full-file encryption. Workbook and worksheet protection settings are independent.</remarks>
        ''' <exception cref="ArgumentException">The password is empty or null.</exception>
        ''' <exception cref="InvalidOperationException">The workbook is closed.</exception>
        Public Sub SetFileEncryptionPassword(password As String)
            If String.IsNullOrEmpty(password) Then Throw New ArgumentException("A file encryption password is required.", NameOf(password))
            SyncLock WorkbookSaveLock
                If IsClosed Then Throw New InvalidOperationException("No workbook is open.")
                _fileEncryptionPassword = password
            End SyncLock
        End Sub

        ''' <summary>Disables file encryption for subsequent saves.</summary>
        ''' <exception cref="InvalidOperationException">The workbook is closed.</exception>
        Public Sub RemoveFileEncryption()
            SyncLock WorkbookSaveLock
                If IsClosed Then Throw New InvalidOperationException("No workbook is open.")
                _fileEncryptionPassword = Nothing
            End SyncLock
        End Sub

        ''' <inheritdoc cref="ExcelDataOperationsBase.SaveCopyAs(String, Boolean?, SaveOptionsForDisabledCalculationEngines)"/>
        ''' <param name="fileEncryptionPassword">A nonempty password to encrypt the copy, or <see langword="Nothing"/> to write an unencrypted copy.</param>
        ''' <remarks>The copy's password does not change the encryption settings of the current workbook.</remarks>
        ''' <exception cref="ArgumentException">The password is an empty string, or the destination is the current workbook path.</exception>
        Public Overloads Sub SaveCopyAs(filePath As String, recalculateWorkbook As Boolean?,
                                       cachedCalculationsOption As SaveOptionsForDisabledCalculationEngines, fileEncryptionPassword As String)
            If fileEncryptionPassword IsNot Nothing AndAlso fileEncryptionPassword.Length = 0 Then
                Throw New ArgumentException("Use a nonempty password or Nothing for an unencrypted copy.", NameOf(fileEncryptionPassword))
            End If
            SyncLock WorkbookSaveLock
                SaveCopyWithEncryption(filePath, recalculateWorkbook, cachedCalculationsOption, fileEncryptionPassword, requireSeparatePath:=True)
            End SyncLock
        End Sub

    End Class

End Namespace
