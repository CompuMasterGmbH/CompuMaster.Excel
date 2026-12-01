Namespace ExcelOps

    ''' <summary>Defines resource limits for opening Open XML workbooks.</summary>
    Public NotInheritable Class OpenXmlPackageLoadLimits

        Private Const MiB As Long = 1024L * 1024

        ''' <summary>Gets the default resource limits for opening an Open XML workbook.</summary>
        Public Shared ReadOnly Property [Default] As New OpenXmlPackageLoadLimits()

        ''' <summary>Creates resource limits for opening Open XML workbooks.</summary>
        ''' <param name="maxInputBytes">The maximum compressed or encrypted input size in bytes.</param>
        ''' <param name="maxZipEntries">The maximum number of entries in the ZIP package.</param>
        ''' <param name="maxEntryBytes">The maximum uncompressed size of a single entry in bytes.</param>
        ''' <param name="maxTotalUncompressedBytes">The maximum combined uncompressed size of all entries in bytes.</param>
        ''' <param name="maxXmlPartBytes">The maximum uncompressed size of an XML, relationship or VML entry in bytes.</param>
        ''' <param name="maxXmlPartCharacters">The maximum character count supported by the XML readers for one part.</param>
        ''' <param name="maxCompressionRatio">The maximum ratio of uncompressed to compressed bytes for a single ZIP entry.</param>
        ''' <param name="maxPasswordHashIterations">The maximum number of password hash iterations allowed during opening.</param>
        ''' <param name="maxEncryptionInfoBytes">The maximum size of the Office encryption metadata stream in bytes.</param>
        ''' <exception cref="ArgumentOutOfRangeException">A limit is nonpositive, or the compression ratio is nonfinite.</exception>
        Public Sub New(Optional maxInputBytes As Long = 128 * MiB,
                       Optional maxZipEntries As Integer = 20000,
                       Optional maxEntryBytes As Long = 512 * MiB,
                       Optional maxTotalUncompressedBytes As Long = 1024 * MiB,
                       Optional maxXmlPartBytes As Long = 128 * MiB,
                       Optional maxXmlPartCharacters As Long = 128 * MiB,
                       Optional maxCompressionRatio As Double = 200,
                       Optional maxPasswordHashIterations As Integer = 1000000,
                       Optional maxEncryptionInfoBytes As Long = MiB)
            If maxInputBytes <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxInputBytes))
            If maxZipEntries <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxZipEntries))
            If maxEntryBytes <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxEntryBytes))
            If maxTotalUncompressedBytes <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxTotalUncompressedBytes))
            If maxXmlPartBytes <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxXmlPartBytes))
            If maxXmlPartCharacters <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxXmlPartCharacters))
            If maxCompressionRatio <= 0 OrElse Double.IsNaN(maxCompressionRatio) OrElse Double.IsInfinity(maxCompressionRatio) Then
                Throw New ArgumentOutOfRangeException(NameOf(maxCompressionRatio))
            End If

            If maxPasswordHashIterations <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxPasswordHashIterations))
            If maxEncryptionInfoBytes <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxEncryptionInfoBytes))

            Me.MaxInputBytes = maxInputBytes
            Me.MaxZipEntries = maxZipEntries
            Me.MaxEntryBytes = maxEntryBytes
            Me.MaxTotalUncompressedBytes = maxTotalUncompressedBytes
            Me.MaxXmlPartBytes = maxXmlPartBytes
            Me.MaxXmlPartCharacters = maxXmlPartCharacters
            Me.MaxCompressionRatio = maxCompressionRatio
            Me.MaxPasswordHashIterations = maxPasswordHashIterations
            Me.MaxEncryptionInfoBytes = maxEncryptionInfoBytes
        End Sub

        ''' <summary>Gets the maximum compressed or encrypted input size in bytes.</summary>
        Public ReadOnly Property MaxInputBytes As Long

        ''' <summary>Gets the maximum number of entries in the ZIP package.</summary>
        Public ReadOnly Property MaxZipEntries As Integer

        ''' <summary>Gets the maximum uncompressed size of a single entry in bytes.</summary>
        Public ReadOnly Property MaxEntryBytes As Long

        ''' <summary>Gets the maximum combined uncompressed size of all ZIP entries in bytes.</summary>
        Public ReadOnly Property MaxTotalUncompressedBytes As Long

        ''' <summary>Gets the maximum uncompressed size of an XML, relationship or VML entry in bytes.</summary>
        Public ReadOnly Property MaxXmlPartBytes As Long

        ''' <summary>Gets the maximum character count supported by the XML readers for one part.</summary>
        Public ReadOnly Property MaxXmlPartCharacters As Long

        ''' <summary>Gets the maximum ratio of uncompressed to compressed bytes for a single ZIP entry.</summary>
        Public ReadOnly Property MaxCompressionRatio As Double

        ''' <summary>Gets the maximum password hash iterations allowed during opening.</summary>
        Public ReadOnly Property MaxPasswordHashIterations As Integer

        ''' <summary>Gets the maximum size of the Office encryption metadata stream in bytes.</summary>
        Public ReadOnly Property MaxEncryptionInfoBytes As Long

    End Class

End Namespace
