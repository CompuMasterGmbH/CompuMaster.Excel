Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private ReadOnly _classicStyle As Integer
        Private ReadOnly _darkPreset As Boolean
        Private Shared ReadOnly MonochromeTints As Double() = {0, 0.35, -0.25, 0.55, -0.4, 0.72}

        Private ReadOnly Property PresetColorGroup As Integer
            Get
                Return (_classicStyle - 1) Mod 8
            End Get
        End Property

        Private Function PresetAccent(index As Integer) As String
            If _classicStyle = 0 OrElse PresetColorGroup = 1 Then Return _chart.Accent(index)
            Dim basis = If(PresetColorGroup = 0, If(_darkPreset, "#FFFFFF", "#616161"), _chart.Accent(PresetColorGroup - 2))
            Return OpenXmlExcelDataOperations.ApplyChartTint(basis, MonochromeTints(index Mod MonochromeTints.Length))
        End Function

        Private Function PresetPlotFill() As String
            If IsCircular Then Return "none"
            If _darkPreset Then Return "#3F3F3F"
            If _classicStyle < 33 OrElse _classicStyle > 40 Then Return "none"
            If PresetColorGroup < 2 Then Return "#E7E7E7"
            Dim muted = OpenXmlExcelDataOperations.ApplyChartTint(_chart.Accent(PresetColorGroup - 2), -0.25)
            Return BlendSrgb(muted, "#FFFFFF", 0.9)
        End Function

        Private Function PresetBarPaint(fill As String, series As XElement, point As XElement, horizontal As Boolean) As String
            If Not (_classicStyle >= 17 AndAlso _classicStyle <= 32 OrElse _darkPreset) OrElse
               Not fill.StartsWith("#", StringComparison.Ordinal) OrElse HasSavedFill(series) OrElse HasSavedFill(point) Then Return fill
            Return AddPresetBarGradient(fill, horizontal)
        End Function

        Private Shared Function HasSavedFill(shape As XElement) As Boolean
            Return shape IsNot Nothing AndAlso shape.Elements().Any(Function(item) item.Name.Namespace = Art AndAlso
                item.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal))
        End Function
    End Class
End Namespace
