Imports System.Globalization
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly ClassicIconSets As New HashSet(Of String)(StringComparer.Ordinal) From {
            "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2",
            "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters"
        }

        Private Shared Function CreateConditionalVisual(rule As ExcelConditionalRule) As OpenXmlCompositeElement
            If rule.Type <> "colorScale" AndAlso rule.Type <> "dataBar" AndAlso rule.Type <> "iconSet" Then
                Throw New NotSupportedException("Authoring this conditional formatting rule type is not supported.")
            End If
            Dim options = rule.Visual
            If options?.Thresholds Is Nothing Then Throw New ArgumentException("The selected visual rule requires thresholds.", NameOf(rule))
            If rule.Formatting IsNot Nothing Then Throw New ArgumentException("A visual rule uses its thresholds and colors.", NameOf(rule))
            Dim thresholds = options.Thresholds.Select(AddressOf CreateConditionalThreshold).ToArray()
            Dim colors = If(options.Colors?.ToArray(), Array.Empty(Of ExcelStyleColor)())
            If colors.Any(Function(color) color Is Nothing OrElse Object.ReferenceEquals(color, ExcelStyleColor.Automatic)) Then
                Throw New ArgumentException("Expected explicit conditional rule colors.", NameOf(rule))
            End If
            Select Case rule.Type
                Case "colorScale"
                    If (thresholds.Length <> 2 AndAlso thresholds.Length <> 3) OrElse colors.Length <> thresholds.Length Then
                        Throw New ArgumentException("A color scale requires two or three corresponding thresholds and colors.", NameOf(rule))
                    End If
                    Dim scale As New ColorScale(thresholds)
                    For Each color In colors
                        scale.AppendChild(WriteStyleColor(New Color(), color))
                    Next
                    Return scale
                Case "dataBar"
                    If thresholds.Length <> 2 OrElse colors.Length <> 1 OrElse options.MinimumBarLength < 0 OrElse
                        options.MaximumBarLength > 100 OrElse options.MinimumBarLength > options.MaximumBarLength Then
                        Throw New ArgumentException("A data bar requires two thresholds, one color and widths in ascending order from 0 to 100.", NameOf(rule))
                    End If
                    Dim bar As New DataBar(thresholds) With {.ShowValue = options.ShowValue,
                        .MinLength = CUInt(options.MinimumBarLength), .MaxLength = CUInt(options.MaximumBarLength)}
                    bar.AppendChild(WriteStyleColor(New Color(), colors(0)))
                    Return bar
                Case Else
                    Dim name = If(options.IconSet, "3TrafficLights1")
                    If Not ClassicIconSets.Contains(name) OrElse thresholds.Length <> AscW(name(0)) - AscW("0"c) Then
                        Throw New ArgumentException("Expected a classic icon set and one threshold for each icon.", NameOf(rule))
                    End If
                    Return New IconSet(thresholds) With {.IconSetValue = New IconSetValues(name), .ShowValue = options.ShowValue, .Reverse = options.ReverseIcons}
            End Select
        End Function

        Private Shared Function CreateConditionalThreshold(value As ExcelConditionalThreshold) As ConditionalFormatValueObject
            If value Is Nothing OrElse Not [Enum].IsDefined(GetType(ExcelConditionalThresholdKind), value.Kind) Then
                Throw New ArgumentException("Expected a valid visual rule threshold.", NameOf(value))
            End If
            Dim text = OptionalStoredRuleFormula(value.Value)
            Select Case value.Kind
                Case ExcelConditionalThresholdKind.Min, ExcelConditionalThresholdKind.Max
                    text = Nothing
                Case ExcelConditionalThresholdKind.Formula
                    If text Is Nothing Then Throw New ArgumentException("Expected a threshold formula.", NameOf(value))
                Case Else
                    Dim number As Double
                    If Not Double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, number) OrElse Double.IsNaN(number) OrElse Double.IsInfinity(number) OrElse
                        (value.Kind <> ExcelConditionalThresholdKind.Num AndAlso (number < 0 OrElse number > 100)) Then
                        Throw New ArgumentException("Expected a valid numeric threshold.", NameOf(value))
                    End If
            End Select
            Return New ConditionalFormatValueObject With {
                .Type = New ConditionalFormatValueObjectValues(ExcelStyleToken(value.Kind.ToString())),
                .Val = If(text Is Nothing, Nothing, New StringValue(text)), .GreaterThanOrEqual = value.IncludeEqual
            }
        End Function

        Private Shared Function ReadConditionalVisual(rule As ConditionalFormattingRule) As ExcelConditionalVisual
            Dim visual = rule.ChildElements.OfType(Of OpenXmlCompositeElement)().
                FirstOrDefault(Function(item) TypeOf item Is ColorScale OrElse TypeOf item Is DataBar OrElse TypeOf item Is IconSet)
            If visual Is Nothing Then Return Nothing
            Dim stops = visual.Elements(Of ConditionalFormatValueObject)().Select(
                Function(item)
                    Dim type = ParseStyleEnum(Of ExcelConditionalThresholdKind)(item.Type?.InnerText)
                    If Not type.HasValue Then Throw New NotSupportedException("Unknown conditional formatting threshold type.")
                    Return New ExcelConditionalThreshold(type.Value, item.Val?.Value, If(item.GreaterThanOrEqual?.Value, True))
                End Function).ToArray()
            Dim bar = TryCast(visual, DataBar)
            Dim icons = TryCast(visual, IconSet)
            Return New ExcelConditionalVisual With {
                .Thresholds = Array.AsReadOnly(stops),
                .Colors = Array.AsReadOnly(visual.Elements(Of Color)().Select(Function(color) ReadStyleColor(color)).ToArray()),
                .IconSet = icons?.IconSetValue?.InnerText,
                .ReverseIcons = If(icons?.Reverse?.Value, False),
                .ShowValue = If(bar?.ShowValue?.Value, If(icons?.ShowValue?.Value, True)),
                .MinimumBarLength = CInt(If(bar?.MinLength?.Value, 10UI)),
                .MaximumBarLength = CInt(If(bar?.MaxLength?.Value, 90UI))
            }
        End Function

    End Class

End Namespace
