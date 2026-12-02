Namespace ExcelOps

    ''' <summary>Controls how embedded worksheet pictures are included in HTML.</summary>
    Public Enum HtmlPictureOutputMode
        ''' <summary>Preserves the current engine's existing HTML output.</summary>
        EngineDefault = 0
        ''' <summary>Embeds pictures as data URLs.</summary>
        Embed = 1
        ''' <summary>Writes separate picture assets and links to them by relative URL.</summary>
        Files = 2
        ''' <summary>Omits pictures from the HTML output.</summary>
        Omit = 3
    End Enum

End Namespace
