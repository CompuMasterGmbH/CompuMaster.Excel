Option Explicit On
Option Strict On

Namespace ExcelOps

    ''' <summary>Identifies a chart rendering backend.</summary>
    Public Enum ChartRenderBackend
        ''' <summary>Uses the current engine's default chart renderer.</summary>
        EngineDefault = 0
        ''' <summary>Uses the Open XML engine's headless SVG renderer.</summary>
        OpenXmlSvg = 1
        ''' <summary>Uses Microsoft Excel's native chart export where available.</summary>
        NativeExcel = 2
    End Enum

    ''' <summary>Controls the format and backend used to render a chart.</summary>
    Public NotInheritable Class ChartExportOptions
        ''' <summary>Gets or sets the rendering backend.</summary>
        Public Property Backend As ChartRenderBackend

        ''' <summary>Gets or sets the requested format alias or file extension.</summary>
        ''' <value>A case-insensitive alias such as <c>svg</c> or <c>.png</c>. Nothing uses the backend's default format.</value>
        Public Property Format As String

        ''' <summary>Gets or sets the optional raster encoder for a vector rendering backend.</summary>
        ''' <value>Nothing leaves the available formats to the selected renderer.</value>
        Public Property RasterEncoder As IChartRasterEncoder

        ''' <summary>Gets or sets the local boundary source for filled map charts.</summary>
        ''' <value>Nothing uses the capabilities of the selected renderer.</value>
        Public Property MapRegionSource As IChartMapRegionSource

        ''' <summary>Gets or sets whether to use current worksheet values for linked chart data.</summary>
        ''' <remarks>The Open XML renderer uses values available in the open workbook, including cached formula results.
        ''' Recalculate the workbook first when the data depends on formulas. The default preserves saved chart caches.</remarks>
        Public Property UseCurrentWorksheetValues As Boolean
    End Class

    ''' <summary>Controls how chart images are included in HTML.</summary>
    Public Enum HtmlChartOutputMode
        ''' <summary>Preserves the current engine's existing HTML output.</summary>
        EngineDefault = 0
        ''' <summary>Embeds chart images as data URLs.</summary>
        Embed = 1
        ''' <summary>Writes chart images alongside the HTML file and links to them.</summary>
        Files = 2
        ''' <summary>Omits chart images from the HTML output.</summary>
        Omit = 3
    End Enum

End Namespace
