Imports System.Collections.ObjectModel
Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Xml

Namespace ExcelOps

    Friend NotInheritable Class HtmlGraphic
        Friend Sub New(bytes As Byte(), mediaType As String, extension As String)
            Me.Bytes = bytes
            Me.MediaType = mediaType
            Me.Extension = extension
        End Sub

        Friend ReadOnly Bytes As Byte()
        Friend ReadOnly MediaType As String
        Friend ReadOnly Extension As String

        Friend Function ToDataUrl() As String
            Return "data:" & MediaType & ";base64," & Convert.ToBase64String(Bytes)
        End Function

        Friend ReadOnly Property DataUrlLength As Long
            Get
                Return 13L + MediaType.Length + 4L * ((Bytes.LongLength + 2L) \ 3L)
            End Get
        End Property
    End Class

    Friend NotInheritable Class HtmlExportMedia
        Private ReadOnly _limits As HtmlExportResourceLimits
        Private ReadOnly _isFileExport As Boolean
        Private ReadOnly _sink As Action(Of IReadOnlyDictionary(Of String, Byte()))
        Private ReadOnly _files As New Dictionary(Of String, Byte())(StringComparer.Ordinal)
        Private _folder As String
        Private _graphics As Integer
        Private _assetBytes As Long

        Friend Sub New(options As HtmlSheetExportOptions, isFileExport As Boolean)
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
            _limits = If(options.ResourceLimits, HtmlExportResourceLimits.Default)
            _isFileExport = isFileExport
            _sink = options.AssetSink
            Cancellation = options.CancellationToken
        End Sub

        Friend ReadOnly Property Cancellation As CancellationToken

        Friend Sub BeginGraphic()
            Cancellation.ThrowIfCancellationRequested()
            CheckLimit(NameOf(_limits.MaxGraphics), _limits.MaxGraphics, CLng(_graphics) + 1L)
            _graphics += 1
        End Sub

        Friend Sub CheckDimensions(width As Double, height As Double)
            If Not (width > 0 AndAlso height > 0) Then Throw New InvalidDataException("A graphic has invalid dimensions.")
            Dim w = Math.Ceiling(width)
            Dim h = Math.Ceiling(height)
            If Math.Max(w, h) > _limits.MaxImageDimension Then
                Throw New HtmlExportLimitExceededException(NameOf(_limits.MaxImageDimension), _limits.MaxImageDimension,
                    If(Math.Max(w, h) >= CDbl(Long.MaxValue), Long.MaxValue, CLng(Math.Max(w, h))))
            End If
            CheckLimit(NameOf(_limits.MaxImagePixels), _limits.MaxImagePixels, CLng(w) * CLng(h))
        End Sub

        Friend Function ReadGraphic(source As Stream, mediaType As String, Optional allowSvg As Boolean = False) As HtmlGraphic
            Dim type = mediaType.ToLowerInvariant()
            Dim extension = HtmlImageHeader.ExtensionForMediaType(type, allowSvg)
            If source.CanSeek Then CheckAssetSize(source.Length - source.Position)
            Using content As New MemoryStream()
                Dim buffer(8191) As Byte
                Do
                    Cancellation.ThrowIfCancellationRequested()
                    Dim remaining = Math.Min(CLng(_limits.MaxAssetBytes), _limits.MaxTotalAssetBytes - _assetBytes) - content.Length
                    Dim size = source.Read(buffer, 0, CInt(Math.Min(buffer.Length, remaining + 1L)))
                    If size = 0 Then Exit Do
                    CheckAssetSize(content.Length + size)
                    content.Write(buffer, 0, size)
                Loop
                Dim bytes = content.ToArray()
                If extension <> "svg" Then
                    Dim size = HtmlImageHeader.Dimensions(bytes, extension)
                    CheckDimensions(size.Width, size.Height)
                End If
                _assetBytes += bytes.LongLength
                Return New HtmlGraphic(bytes, type, extension)
            End Using
        End Function

        Friend Function ReadChart(chart As RenderedChart, Optional requireSvg As Boolean? = Nothing) As HtmlGraphic
            Dim isSvg = String.Equals(chart.MediaType, "image/svg+xml", StringComparison.OrdinalIgnoreCase)
            If requireSvg.HasValue AndAlso isSvg <> requireSvg.Value Then
                Throw New NotSupportedException($"The chart renderer returned unexpected image type '{chart.MediaType}'.")
            End If
            Using source = chart.OpenRead()
                Dim graphic = ReadGraphic(source, chart.MediaType, allowSvg:=isSvg)
                If isSvg AndAlso Not requireSvg.HasValue Then
                    source.Position = 0
                    Using reader = XmlReader.Create(source, New XmlReaderSettings With {.DtdProcessing = DtdProcessing.Prohibit, .XmlResolver = Nothing})
                        reader.MoveToContent()
                        Dim width, height As Double
                        If reader.LocalName <> "svg" OrElse reader.NamespaceURI <> "http://www.w3.org/2000/svg" OrElse
                            Not Double.TryParse(reader.GetAttribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, width) OrElse
                            Not Double.TryParse(reader.GetAttribute("height"), NumberStyles.Float, CultureInfo.InvariantCulture, height) Then
                            Throw New NotSupportedException("The generated SVG must declare its width and height in pixels.")
                        End If
                        CheckDimensions(width, height)
                    End Using
                End If
                Return graphic
            End Using
        End Function

        Friend Function SourceUrl(output As HtmlExportWriter, graphic As HtmlGraphic, kind As String, separate As Boolean) As String
            If Not separate Then
                output.ReserveInline(graphic.DataUrlLength)
                Return graphic.ToDataUrl()
            End If
            If Not _isFileExport AndAlso _sink Is Nothing Then
                Throw New ArgumentException("Files output requires a file name or HtmlSheetExportOptions.AssetSink.")
            End If
            If _folder Is Nothing Then _folder = kind & "s-" & Guid.NewGuid().ToString("N")
            Dim name = _folder & "/" & kind & "-" & (_files.Count + 1).ToString("D4", CultureInfo.InvariantCulture) & "." & graphic.Extension
            _files.Add(name, graphic.Bytes)
            Return name
        End Function

        Friend Sub PublishAssets()
            Cancellation.ThrowIfCancellationRequested()
            If _files.Count <> 0 Then _sink.Invoke(New ReadOnlyDictionary(Of String, Byte())(_files))
        End Sub

        Friend Async Function WriteFileAsync(fileName As String, html As StringBuilder, useAsync As Boolean) As Task
            Cancellation.ThrowIfCancellationRequested()
            Dim target = Path.GetFullPath(fileName)
            If Directory.Exists(target) Then Throw New UnauthorizedAccessException("The HTML export target is a directory.")
            Dim folder = Path.GetDirectoryName(target)
            Dim temporary = Path.Combine(folder, ".excelops-" & Guid.NewGuid().ToString("N") & ".tmp")
            Dim assetDirectory As String = Nothing
            Dim createdAssets As New List(Of String)
            Dim temporaryCreated = False
            Dim committed = False
            Try
                If _files.Count > 0 Then
                    Dim destination = Path.Combine(folder, _folder)
                    If Directory.Exists(destination) Then Throw New IOException("The generated HTML asset directory already exists.")
                    Directory.CreateDirectory(destination)
                    assetDirectory = destination
                    For Each asset In _files
                        Cancellation.ThrowIfCancellationRequested()
                        Dim assetPath = Path.Combine(destination, asset.Key.Substring(_folder.Length + 1))
                        Using stream As New FileStream(assetPath, FileMode.CreateNew, FileAccess.Write, FileShare.None, 4096, useAsync)
                            createdAssets.Add(assetPath)
                            If useAsync Then
                                Await stream.WriteAsync(asset.Value, 0, asset.Value.Length, Cancellation).ConfigureAwait(False)
                            Else
                                stream.Write(asset.Value, 0, asset.Value.Length)
                            End If
                        End Using
                    Next
                End If
                Using stream As New FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None, 4096, useAsync),
                      writer As New StreamWriter(stream, New UTF8Encoding(encoderShouldEmitUTF8Identifier:=True))
                    temporaryCreated = True
                    Dim buffer(8191) As Char
                    Dim offset = 0
                    While offset < html.Length
                        Cancellation.ThrowIfCancellationRequested()
                        Dim count = Math.Min(buffer.Length, html.Length - offset)
                        html.CopyTo(offset, buffer, 0, count)
                        If useAsync Then
                            Await writer.WriteAsync(buffer, 0, count).ConfigureAwait(False)
                        Else
                            writer.Write(buffer, 0, count)
                        End If
                        offset += count
                    End While
                End Using
                Cancellation.ThrowIfCancellationRequested()
                If File.Exists(target) Then
                    File.Replace(temporary, target, Nothing)
                Else
                    File.Move(temporary, target)
                End If
                committed = True
            Finally
                If Not committed Then
                    If temporaryCreated Then File.Delete(temporary)
                    For Each assetPath In createdAssets
                        File.Delete(assetPath)
                    Next
                    If assetDirectory IsNot Nothing Then Directory.Delete(assetDirectory, recursive:=False)
                End If
            End Try
        End Function

        Private Sub CheckAssetSize(size As Long)
            CheckLimit(NameOf(_limits.MaxAssetBytes), _limits.MaxAssetBytes, size)
            CheckLimit(NameOf(_limits.MaxTotalAssetBytes), _limits.MaxTotalAssetBytes, _assetBytes + size)
        End Sub

        Friend Shared Sub CheckLimit(name As String, limit As Long, required As Long)
            If required > limit Then Throw New HtmlExportLimitExceededException(name, limit, required)
        End Sub
    End Class

End Namespace
