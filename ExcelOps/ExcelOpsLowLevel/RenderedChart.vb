Option Explicit On
Option Strict On

Imports System.IO
Imports System.Text.RegularExpressions

Namespace ExcelOps

    ''' <summary>Contains an encoded chart image and its format metadata.</summary>
    Public NotInheritable Class RenderedChart
        Private Shared ReadOnly MimePattern As New Regex("\Aimage/[a-zA-Z0-9][a-zA-Z0-9.+-]*\z", RegexOptions.CultureInvariant)
        Private Shared ReadOnly ExtensionPattern As New Regex("\A[a-zA-Z0-9]+\z", RegexOptions.CultureInvariant)
        Private ReadOnly _data As Byte()

        ''' <summary>Creates a chart image from encoded data.</summary>
        ''' <param name="data">The complete image payload, copied by this constructor.</param>
        ''' <param name="mediaType">An image MIME type, such as <c>image/svg+xml</c>.</param>
        ''' <param name="fileExtension">The canonical file extension without a leading dot.</param>
        ''' <param name="name">The chart name or accessible label.</param>
        ''' <exception cref="ArgumentNullException"><paramref name="data"/> is null.</exception>
        ''' <exception cref="ArgumentException">The data is empty or the format metadata is invalid.</exception>
        Public Sub New(data As Byte(), mediaType As String, fileExtension As String, name As String)
            If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
            If data.Length = 0 Then Throw New ArgumentException("The chart image is empty.", NameOf(data))
            If mediaType Is Nothing OrElse Not MimePattern.IsMatch(mediaType) Then Throw New ArgumentException("An image MIME type is required.", NameOf(mediaType))
            If fileExtension Is Nothing OrElse Not ExtensionPattern.IsMatch(fileExtension) Then Throw New ArgumentException("An image file extension without a dot is required.", NameOf(fileExtension))
            _data = DirectCast(data.Clone(), Byte())
            Me.MediaType = mediaType
            Me.FileExtension = fileExtension
            Me.Name = If(name, String.Empty)
        End Sub

        ''' <summary>Gets the MIME type of the image.</summary>
        Public ReadOnly Property MediaType As String

        ''' <summary>Gets the canonical file extension without a leading dot.</summary>
        Public ReadOnly Property FileExtension As String

        ''' <summary>Gets the chart name or accessible label.</summary>
        Public ReadOnly Property Name As String

        ''' <summary>Returns a copy of the encoded image bytes.</summary>
        ''' <returns>The encoded image.</returns>
        Public Function ToArray() As Byte()
            Return DirectCast(_data.Clone(), Byte())
        End Function

        ''' <summary>Opens the encoded image for reading.</summary>
        ''' <returns>A new read-only stream positioned at the start of the image.</returns>
        Public Function OpenRead() As Stream
            Return New MemoryStream(_data, writable:=False)
        End Function

        Friend Function DataUrl() As String
            Return "data:" & MediaType & ";base64," & Convert.ToBase64String(_data)
        End Function
    End Class

End Namespace
