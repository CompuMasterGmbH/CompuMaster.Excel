Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Partial Class FormulaCalculation

            Private Shared ReadOnly FormulaTextTokens As New Regex(
                """(?:[^""]|"""")*""|'(?:[^']|'')*'|" &
                "(?<name>[\p{L}_][\p{L}\p{M}\p{Nd}_.]*)(?=\s*\()|(?<prefix>_xlpm\.)|" &
                "(?<error>#[A-Z][A-Z0-9/?!._]*)|(?<decimal>(?<![\p{L}\p{M}\p{Nd}_.])(?:[0-9]+\.[0-9]*|\.[0-9]+))|" &
                "(?<![\p{L}\p{Nd}_.])(?:TRUE|FALSE)(?![\p{L}\p{Nd}_.])|[{},;]",
                RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
            Private Const DisplayQuotedTokens As String = """(?:[^""]|"""")*""|'(?:[^']|'')*'"
            Private Shared ReadOnly StorageDisplayOperators As New Regex(
                DisplayQuotedTokens & "|(?<![\p{L}\p{M}\p{Nd}_.])_xlfn\.(?<operator>SINGLE|ANCHORARRAY)(?=\s*\()",
                RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
            Private Shared ReadOnly DisplaySyntaxTokens As New Regex(DisplayQuotedTokens & "|[()+\-*/^&=<>%,;]", RegexOptions.CultureInvariant)
            Private Const DisplayCellAddress As String = "\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}"
            Private Const LegacyDisplayArea As String =
                "(?:'[^']*(?:''[^']*)*'!|[\p{L}_][\p{L}\p{M}\p{Nd}_.]*!)?(?:" &
                DisplayCellAddress & "(?::" & DisplayCellAddress & "|#)|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[1-9][0-9]*:\$?[1-9][0-9]*)"
            Private Shared ReadOnly LegacyDisplayOperands As New Regex(
                "(?<![\p{L}\p{M}\p{Nd}_.@$])(?<area>" & LegacyDisplayArea & ")(?![\p{L}\p{M}\p{Nd}_.!$#])|" &
                DisplayQuotedTokens & "|[()]", RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
            Private Shared ReadOnly LegacyDisplayReference As New Regex(
                "\A" & LegacyDisplayArea & "\z", RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
            Private Shared ReadOnly LegacyUniqueCall As New Regex(
                "\A(?:_xlfn\.)?UNIQUE\s*\(", RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
            Private Shared ReadOnly GermanFormulaNames As New Lazy(Of IReadOnlyDictionary(Of String, String))(AddressOf LoadGermanFormulaNames)

            Private Shared Function LoadGermanFormulaNames() As IReadOnlyDictionary(Of String, String)
                Dim names As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
                Using stream = GetType(OpenXmlExcelDataOperations).Assembly.GetManifestResourceStream("CompuMaster.Excel.OpenXml.GermanFormulaNames.tsv")
                    Using reader As New StreamReader(stream)
                        While Not reader.EndOfStream
                            Dim line = reader.ReadLine()
                            Dim separator = line.IndexOf(ChrW(9))
                            names.Add(line.Substring(0, separator), line.Substring(separator + 1))
                        End While
                    End Using
                End Using
                Return names
            End Function

            Private Function DisplayFormula(formula As String, legacyScalar As Boolean) As String
                formula = DisplayReferenceOperators(formula)
                If legacyScalar Then formula = DisplayImplicitIntersections(formula)
                Dim german = ConversionCulture.TwoLetterISOLanguageName = "de"
                Dim arrayDepth = 0
                Return "=" & FormulaTextTokens.Replace(formula,
                    Function(match)
                        Dim token = match.Value
                        If match.Groups("name").Success Then
                            For Each prefix In {"_xlfn.", "_xlws."}
                                If token.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) Then token = token.Substring(prefix.Length)
                            Next
                            Dim localized As String = Nothing
                            If german AndAlso GermanFormulaNames.Value.TryGetValue(token, localized) Then Return localized
                            Return token
                        End If
                        If match.Groups("prefix").Success Then Return String.Empty
                        If Not german Then Return token
                        If token = "{" Then arrayDepth += 1
                        If token = "}" Then arrayDepth -= 1
                        If token = "," Then Return If(arrayDepth > 0, ".", ";")
                        If token.Equals("TRUE", StringComparison.OrdinalIgnoreCase) Then Return "WAHR"
                        If token.Equals("FALSE", StringComparison.OrdinalIgnoreCase) Then Return "FALSCH"
                        If match.Groups("decimal").Success Then Return If(token(0) = "."c, "0", "") & token.Replace("."c, ","c)
                        If match.Groups("error").Success Then Return DisplayGermanError(token)
                        Return token
                    End Function)
            End Function

            Private Shared Function DisplayImplicitIntersections(formula As String) As String
                If LegacyUniqueCall.IsMatch(formula) Then Return "@" & formula
                Dim depth = 0
                Dim start = 0
                Dim result As New StringBuilder(formula.Length)
                For Each token As Match In LegacyDisplayOperands.Matches(formula)
                    Select Case token.Value
                        Case "(" : depth += 1
                        Case ")" : depth -= 1
                        Case Else
                            If depth <> 0 OrElse Not token.Groups("area").Success Then Continue For
                            Dim previous = token.Index - 1
                            While previous >= 0 AndAlso Char.IsWhiteSpace(formula(previous))
                                previous -= 1
                            End While
                            If previous >= 0 AndAlso formula(previous) = "@"c Then Continue For
                            result.Append(formula, start, token.Index - start).Append("@"c).Append(token.Value)
                            start = token.Index + token.Length
                    End Select
                Next
                If start = 0 Then Return formula
                Return result.Append(formula, start, formula.Length - start).ToString()
            End Function

            Private Shared Function DisplayReferenceOperators(formula As String, Optional nesting As Integer = 0) As String
                If nesting = 64 Then Return formula
                Dim start = 0
                Dim result As New StringBuilder(formula.Length)
                For Each candidate As Match In StorageDisplayOperators.Matches(formula)
                    If candidate.Index < start OrElse Not candidate.Groups("operator").Success Then Continue For
                    Dim opening = candidate.Index + candidate.Length
                    While Char.IsWhiteSpace(formula(opening))
                        opening += 1
                    End While
                    Dim depth = 1
                    Dim finish = -1
                    Dim wrap = False
                    For Each token As Match In DisplaySyntaxTokens.Matches(formula, opening + 1)
                        Select Case token.Value
                            Case "(" : depth += 1
                            Case ")"
                                depth -= 1
                                If depth = 0 Then
                                    finish = token.Index
                                    Exit For
                                End If
                            Case Else
                                If depth = 1 AndAlso token.Length = 1 Then wrap = True
                        End Select
                    Next
                    If finish < 0 Then Continue For
                    result.Append(formula, start, candidate.Index - start)
                    Dim argument = DisplayReferenceOperators(formula.Substring(opening + 1, finish - opening - 1), nesting + 1)
                    If candidate.Groups("operator").Value.Equals("SINGLE", StringComparison.OrdinalIgnoreCase) Then
                        Dim trimmed = argument.Trim()
                        Dim unaryReference = trimmed.Length > 1 AndAlso "+-".Contains(trimmed(0)) AndAlso
                            LegacyDisplayReference.IsMatch(trimmed.Substring(1))
                        result.Append(If(wrap AndAlso Not unaryReference, "@(" & argument & ")", "@" & argument))
                    Else
                        Dim trimmed = argument.TrimEnd()
                        result.Append(trimmed).Append("#"c).Append(argument, trimmed.Length, argument.Length - trimmed.Length)
                    End If
                    start = finish + 1
                Next
                If start = 0 Then Return formula
                Return result.Append(formula, start, formula.Length - start).ToString()
            End Function

            Private Shared Function DisplayGermanError(errorCode As String) As String
                Select Case errorCode.ToUpperInvariant()
                    Case "#VALUE!" : Return "#WERT!"
                    Case "#REF!" : Return "#BEZUG!"
                    Case "#NUM!" : Return "#ZAHL!"
                    Case "#N/A" : Return "#NV"
                    Case "#SPILL!" : Return "#ÜBERLAUF!"
                    Case Else : Return errorCode
                End Select
            End Function

        End Class

    End Class

End Namespace
