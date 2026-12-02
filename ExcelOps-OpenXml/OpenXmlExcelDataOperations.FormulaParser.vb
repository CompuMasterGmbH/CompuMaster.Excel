Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Delegate Function FormulaExpression(calculation As FormulaCalculation, formulaCell As ExcelCell) As Object

        Private NotInheritable Class FormulaParser
            Private Shared ReadOnly TokenPattern As New Regex(
                "\G\s*(""(?:[^""]|"""")*""|'(?:[^']|'')*'|#REF!(?:\$?[A-Z]{1,3}(?:\$?[1-9][0-9]{0,6})?|\$?[1-9][0-9]{0,6})(?![A-Z0-9_.$])|#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A|GETTING_DATA|SPILL!|CALC!)(?![A-Z0-9_.$])|#[A-Z0-9/?!._]+|(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?|\[[0-9]+\](?:[\p{L}_][\p{L}\p{M}0-9_.$]*|(?=!))|\$[1-9][0-9]{0,6}|\$?[\p{L}_][\p{L}\p{M}0-9_.$]*|<=|>=|<>|[=<>+\-*/^&%(),:!{};@])",
                RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
            Private Shared ReadOnly CellAddressPattern As New Regex("^\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}$",
                RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
            Private Shared ReadOnly WholeColumnAddress As New Regex("^\$?[A-Z]{1,3}$", RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
            Private Shared ReadOnly WholeRowAddress As New Regex("^\$?[1-9][0-9]{0,6}$", RegexOptions.CultureInvariant)
            Private Shared ReadOnly UnsupportedSheetCharacters As Char() = {"["c, "]"c, ":"c}
            Private Shared ReadOnly CatalogFunctionNames As New Lazy(Of HashSet(Of String))(AddressOf ReadCatalogFunctionNames)
            Private ReadOnly _tokens As New List(Of String)
            Private ReadOnly _spaceBeforeToken As New HashSet(Of Integer)
            Private ReadOnly _tokenStarts As List(Of Integer)
            Private ReadOnly _storagePrefixes As SortedDictionary(Of Integer, String)
            Private _position As Integer
            Private _bareGroupingLambda As Boolean
            Private ReadOnly _requireAbsoluteReferences As Boolean
            Private _localNames As Dictionary(Of String, Object)
            Private _pivotFieldResolver As Func(Of String, FormulaExpression)
            Private _pivotItemResolver As Func(Of String, String, FormulaExpression)

            Private Sub New(formula As String, requireAbsoluteReferences As Boolean, Optional collectStoragePrefixes As Boolean = False)
                _requireAbsoluteReferences = requireAbsoluteReferences
                If collectStoragePrefixes Then
                    _tokenStarts = New List(Of Integer)()
                    _storagePrefixes = New SortedDictionary(Of Integer, String)()
                End If
                formula = formula.Trim()
                If formula.Length > 0 AndAlso formula(0) = "="c Then formula = formula.Substring(1).Trim()
                ' Excel permits 8,192 characters in worksheet formula contents.
                If formula.Length > 8192 Then Throw New NotSupportedException("This formula exceeds the Excel formula length limit.")
                Dim offset = 0
                While offset < formula.Length
                    Dim token = TokenPattern.Match(formula, offset)
                    If Not token.Success Then
                        Dim start = SkipWhitespace(formula, offset)
                        If start >= formula.Length OrElse formula(start) <> "["c Then
                            Throw New NotSupportedException("Unsupported formula syntax at character " & (start + 1).ToString(CultureInfo.InvariantCulture) & ".")
                        End If
                        offset = ReadTableSelector(formula, start)
                        _tokens.Add(formula.Substring(start, offset - start))
                        _tokenStarts?.Add(start)
                        Continue While
                    End If
                    If token.Groups(1).Index > offset Then _spaceBeforeToken.Add(_tokens.Count)
                    _tokens.Add(token.Groups(1).Value)
                    If _storagePrefixes IsNot Nothing Then _tokenStarts.Add(token.Groups(1).Index)

                    offset += token.Length
                End While
            End Sub

            Friend Shared Function Parse(formula As String, Optional requireAbsoluteReferences As Boolean = False) As FormulaExpression
                Dim parser As New FormulaParser(formula, requireAbsoluteReferences)
                Dim expression = parser.ParseExpression(1)
                If parser.Current IsNot Nothing Then Throw New NotSupportedException("Unexpected formula token " & parser.Current & ".")
                Return expression
            End Function

            Friend Shared Function ParsePivotArithmetic(formula As String, resolveField As Func(Of String, FormulaExpression),
                                                        Optional resolveItem As Func(Of String, String, FormulaExpression) = Nothing) As FormulaExpression
                Dim parser As New FormulaParser(formula, requireAbsoluteReferences:=False) With {
                    ._pivotFieldResolver = resolveField, ._pivotItemResolver = resolveItem
                }
                Dim allowed = New HashSet(Of String)(StringComparer.Ordinal) From {"(", ")", "+", "-", "*", "/", "^", "%"}
                For Each token In parser._tokens
                    If allowed.Contains(token) OrElse Char.IsLetter(token(0)) OrElse token(0) = "_"c OrElse token(0) = "'"c OrElse
                        Char.IsDigit(token(0)) OrElse token(0) = "."c OrElse
                        (resolveItem IsNot Nothing AndAlso token(0) = "["c) Then Continue For
                    Throw New NotSupportedException("A calculated PivotTable expression supports arithmetic and source names.")
                Next
                Dim result = parser.ParseExpression(1)
                If parser.Current IsNot Nothing Then Throw New NotSupportedException("Unexpected token in a calculated PivotTable expression.")
                Return result
            End Function

            Friend Shared Function NormalizeLambdaStorage(formula As String) As String
                Try
                    Dim parser As New FormulaParser(formula, requireAbsoluteReferences:=False, collectStoragePrefixes:=True)
                    parser.ParseExpression(1)
                    If parser.Current IsNot Nothing OrElse parser._storagePrefixes.Count = 0 Then Return formula
                    Dim normalized As New StringBuilder(formula)
                    For Each prefix In parser._storagePrefixes.Reverse()
                        normalized.Insert(prefix.Key, prefix.Value)
                    Next
                    Return normalized.ToString()
                Catch ex As NotSupportedException
                    ' Deferred formulas can carry syntax outside the portable evaluator.
                    Return formula
                End Try
            End Function

            Private Sub AddStoragePrefix(index As Integer, prefix As String)
                If _storagePrefixes Is Nothing OrElse _tokens(index).StartsWith(prefix, StringComparison.OrdinalIgnoreCase) Then Return
                _storagePrefixes(_tokenStarts(index)) = prefix
            End Sub

            Private ReadOnly Property Current As String
                Get
                    Return If(_position < _tokens.Count, _tokens(_position), Nothing)
                End Get
            End Property

            Private Function Consume() As String
                Dim token = Current
                If token Is Nothing Then Throw New NotSupportedException("The formula ends unexpectedly.")
                _position += 1
                Return token
            End Function

            Private Function Match(token As String) As Boolean
                If Current <> token Then Return False
                _position += 1
                Return True
            End Function

            Private Sub Expect(token As String)
                If Not Match(token) Then Throw New NotSupportedException("Expected formula token " & token & ".")
            End Sub

            Private Function ParseExpression(minimumPrecedence As Integer) As FormulaExpression
                If Not HasFormulaStackSpace() Then Throw New NotSupportedException("The nested formula expression exceeds the supported parsing depth.", New InsufficientExecutionStackException())
                Dim left = ParsePrimary()
                While Current = "(" AndAlso Not _spaceBeforeToken.Contains(_position)
                    Consume()
                    Dim callable = left
                    Dim arguments = ParseArguments()
                    left = Function(calculation, formulaCell) calculation.InvokeFormulaLambda(
                        calculation.EvaluateExpression(callable, formulaCell), arguments, formulaCell)
                End While
                Do
                    Dim operation = Current
                    Dim implicitIntersection = IsSpaceIntersection(operation)
                    Dim precedence = If(implicitIntersection, 7, OperatorPrecedence(operation))
                    If precedence < minimumPrecedence Then Exit Do
                    If Not implicitIntersection Then Consume()
                    If implicitIntersection Then
                        Dim first = left
                        Dim second = ParseExpression(precedence + 1)
                        left = Function(calculation, formulaCell) calculation.EvaluateReferenceIntersection(first, second, formulaCell)
                    ElseIf operation = "%" Then
                        left = UnaryExpression(operation, left)
                    Else
                        Dim right = ParseExpression(precedence + 1)
                        left = If(operation = ":", RangeExpression(left, right), BinaryExpression(operation, left, right))
                    End If
                Loop
                Return left
            End Function

            Private Function IsSpaceIntersection(token As String) As Boolean
                If token Is Nothing OrElse Not _spaceBeforeToken.Contains(_position) Then Return False
                Return token = "(" OrElse token(0) = "'"c OrElse token(0) = "$"c OrElse token(0) = "_"c OrElse Char.IsLetter(token(0))
            End Function

            Private Function ParsePrimary() As FormulaExpression
                Dim tokenIndex = _position
                Dim token = Consume()
                If token = "+" OrElse token = "-" Then Return UnaryExpression(token, ParseExpression(7))
                If token = "@" Then
                    Dim argument = ParseExpression(7)
                    Return Function(calculation, formulaCell) calculation.ImplicitIntersection(calculation.EvaluateExpression(argument, formulaCell), formulaCell)
                End If
                If token = "(" Then
                    Dim inner = ParseExpression(1)
                    If Not Match(",") Then
                        Expect(")")
                        Return inner
                    End If
                    Dim areas As New List(Of FormulaExpression) From {inner}
                    Do
                        areas.Add(ParseExpression(1))
                    Loop While Match(",")
                    Expect(")")
                    Return Function(calculation, formulaCell) calculation.EvaluateReferenceUnion(areas, formulaCell)
                End If
                If _pivotFieldResolver IsNot Nothing Then
                    Dim number As Double
                    If Double.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, number) Then
                        Return Function(calculation, formulaCell) number
                    End If
                    Dim name = UnquoteSheetName(token)
                    If _pivotItemResolver IsNot Nothing AndAlso Current IsNot Nothing AndAlso Current(0) = "["c Then
                        Dim selector = Consume()
                        Return _pivotItemResolver(name, UnquoteSheetName(selector.Substring(1, selector.Length - 2)))
                    End If
                    Return _pivotFieldResolver(name)
                End If
                If token = "{" Then Return ParseArrayConstant()
                If token(0) = """"c Then
                    Dim contents = ReadTextLiteral(token)
                    Return Function(calculation, formulaCell) contents
                End If
                If token(0) = "#"c Then
                    If IsBrokenReference(token) Then Return BrokenReferenceExpression()
                    Dim excelError = ReadErrorLiteral(token)
                    Return Function(calculation, formulaCell) excelError
                End If
                If Current <> "(" AndAlso Current <> "!" AndAlso (_bareGroupingLambda OrElse token.StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase)) AndAlso
                    NativeLambdaFunctions.Contains(NativeLambdaName(token)) AndAlso
                    (_localNames Is Nothing OrElse Not _localNames.ContainsKey(LocalName(token))) Then
                    AddStoragePrefix(tokenIndex, "_xleta.")
                    Dim callback As New FormulaLambda(NativeLambdaName(token))
                    Return Function(calculation, formulaCell) callback
                End If
                If Current = ":" AndAlso _position + 2 < _tokens.Count AndAlso _tokens(_position + 2) = "!" AndAlso
                    Not CellAddressPattern.IsMatch(token) AndAlso Not token.StartsWith("[", StringComparison.Ordinal) Then
                    Consume()
                    Dim lastToken = Consume()
                    Expect("!")
                    Dim reference = ParseThreeDimensionalReference(UnquoteSheetName(token), UnquoteSheetName(lastToken))
                    If token(0) = "'"c AndAlso lastToken(0) = "'"c Then
                        Return Function(calculation, formulaCell) New FormulaError("#NAME?")
                    End If
                    Return reference
                End If
                If Match("!") Then
                    Dim sheetName = UnquoteSheetName(token)
                    Dim workbookIndex As Integer? = Nothing
                    If sheetName.StartsWith("[", StringComparison.Ordinal) Then
                        Dim close = sheetName.IndexOf("]"c)
                        Dim index As Integer
                        If close < 2 OrElse Not Integer.TryParse(sheetName.Substring(1, close - 1), NumberStyles.None, CultureInfo.InvariantCulture, index) Then
                            Throw New NotSupportedException("The external reference must use a workbook index from the XLSX package.")
                        End If
                        sheetName = sheetName.Substring(close + 1)
                        If index > 0 Then
                            workbookIndex = index
                        ElseIf sheetName.Length = 0 Then
                            Dim name = Consume()
                            Return Function(calculation, formulaCell) calculation.EvaluateDefinedName(name, Nothing, formulaCell, workbookScopeOnly:=True)
                        End If
                    End If
                    Dim separator = sheetName.IndexOf(":"c)
                    If separator >= 0 AndAlso Not workbookIndex.HasValue Then
                        Return ParseThreeDimensionalReference(sheetName.Substring(0, separator), sheetName.Substring(separator + 1))
                    End If
                    If (sheetName.Length = 0 AndAlso Not workbookIndex.HasValue) OrElse sheetName.IndexOfAny(UnsupportedSheetCharacters) >= 0 Then
                        Throw New NotSupportedException("Unsupported worksheet name or 3-D reference.")
                    End If
                    Return ParseReferenceOrName(If(sheetName.Length = 0, Nothing, sheetName), Consume(), workbookIndex)
                End If
                If token(0) = "["c Then Return ParseTableReference(Nothing, token, Nothing, Nothing)
                If IsTableSelector(Current) Then Return ParseTableReference(token, Consume(), Nothing, Nothing)
                If Current = "(" AndAlso (Not CellAddressPattern.IsMatch(token) OrElse Not _spaceBeforeToken.Contains(_position)) Then
                    Consume()
                    If token.Equals("LET", StringComparison.OrdinalIgnoreCase) OrElse
                        token.Equals("_xlfn.LET", StringComparison.OrdinalIgnoreCase) Then Return ParseLet()
                    If token.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase) OrElse
                        token.Equals("_xlfn.LAMBDA", StringComparison.OrdinalIgnoreCase) Then Return ParseLambda()
                    Return ParseFunction(token)
                End If

                Dim wholeAxis = TryParseWholeAxis(Nothing, token, Nothing)
                If wholeAxis IsNot Nothing Then Return wholeAxis
                If Char.IsDigit(token(0)) OrElse token(0) = "."c Then
                    Dim value = ReadNumberLiteral(token)
                    Return Function(calculation, formulaCell) value
                End If
                If String.Equals(token, "TRUE", StringComparison.OrdinalIgnoreCase) Then Return Function(calculation, formulaCell) True
                If String.Equals(token, "FALSE", StringComparison.OrdinalIgnoreCase) Then Return Function(calculation, formulaCell) False
                Dim binding As Object = Nothing
                If _localNames IsNot Nothing AndAlso _localNames.TryGetValue(LocalName(token), binding) Then
                    AddStoragePrefix(tokenIndex, "_xlpm.")
                    Return Function(calculation, formulaCell) calculation.ReadLocalName(binding)
                End If
                Return ParseReferenceOrName(Nothing, token, Nothing)
            End Function

            Private Shared Function UnquoteSheetName(token As String) As String
                Return If(token(0) = "'"c, token.Substring(1, token.Length - 2).Replace("''", "'"), token)
            End Function

            Private Function ParseThreeDimensionalReference(firstSheet As String, lastSheet As String) As FormulaExpression
                If firstSheet.Length = 0 OrElse lastSheet.Length = 0 OrElse
                    firstSheet.IndexOfAny(UnsupportedSheetCharacters) >= 0 OrElse lastSheet.IndexOfAny(UnsupportedSheetCharacters) >= 0 Then
                    Throw New NotSupportedException("Unsupported sheet range in a 3-D reference.")
                End If
                Dim token = Consume()
                If IsBrokenReference(token) Then Return BrokenReferenceExpression()
                Dim reference = If(CellAddressPattern.IsMatch(token), ParseReference(firstSheet, token, Nothing),
                                   TryParseWholeAxis(firstSheet, token, Nothing))
                If reference Is Nothing Then Throw New NotSupportedException("A 3-D reference requires a cell or range address.")
                Return Function(calculation, formulaCell)
                           Dim result = calculation.EvaluateExpression(reference, formulaCell)
                           If TypeOf result Is FormulaError Then Return result
                           Return calculation.EvaluateThreeDimensionalReference(firstSheet, lastSheet, DirectCast(result, FormulaArea))
                       End Function
            End Function

            Private Function ParseArrayConstant() As FormulaExpression
                Dim values As New List(Of Object)
                Dim rows = 0
                Dim columns = 0
                Do
                    Dim rowLength = 0
                    Do
                        values.Add(ReadArrayConstantElement())
                        rowLength += 1
                    Loop While Match(",")
                    If rows = 0 Then columns = rowLength
                    If rowLength <> columns Then Throw New NotSupportedException("Array constant rows must have the same number of elements.")
                    rows += 1
                Loop While Match(";")
                Expect("}")
                Dim matrix As New FormulaMatrix(rows, columns, values.ToArray())
                Return Function(calculation, formulaCell) calculation.EvaluateArrayConstant(matrix)
            End Function

            Private Function ReadArrayConstantElement() As Object
                Dim token = Consume()
                If token = "+" OrElse token = "-" Then
                    Dim number = Consume()
                    If Not Char.IsDigit(number(0)) AndAlso number(0) <> "."c Then
                        Throw New NotSupportedException("A signed array constant element must be a number.")
                    End If
                    Return ReadNumberLiteral(token & number)
                End If
                If Char.IsDigit(token(0)) OrElse token(0) = "."c Then Return ReadNumberLiteral(token)
                If token(0) = """"c Then Return ReadTextLiteral(token)
                If token(0) = "#"c Then Return ReadErrorLiteral(token)
                If token.Equals("TRUE", StringComparison.OrdinalIgnoreCase) Then Return True
                If token.Equals("FALSE", StringComparison.OrdinalIgnoreCase) Then Return False
                Throw New NotSupportedException("An array constant must contain literal numbers, text, logical values or Excel errors.")
            End Function

            Private Shared Function ReadTextLiteral(token As String) As String
                Return token.Substring(1, token.Length - 2).Replace("""""", """")
            End Function

            Private Shared Function ReadNumberLiteral(token As String) As Object
                Dim number As Double
                Return If(Double.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, number),
                    FormulaCalculation.FiniteNumber(number), New FormulaError("#NUM!"))
            End Function

            Private Shared Function ReadErrorLiteral(token As String) As FormulaError
                Dim code = token.ToUpperInvariant()
                Select Case code
                    Case "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", SpillErrorCode, CalcErrorCode
                        Return New FormulaError(code)
                    Case Else
                        Throw New NotSupportedException("Unsupported Excel error literal " & token & ".")
                End Select
            End Function

            Private Function ParseLet() As FormulaExpression
                Dim outerNames = _localNames
                _localNames = If(outerNames Is Nothing,
                    New Dictionary(Of String, Object)(StringComparer.OrdinalIgnoreCase),
                    New Dictionary(Of String, Object)(outerNames, StringComparer.OrdinalIgnoreCase))
                Dim names As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                Dim bindings As New List(Of (Key As Object, Value As FormulaExpression))
                Try
                    Do
                        Dim nameIndex = _position
                        Dim name = LocalName(Consume())
                        If Not IsValidDefinedNameToken(name) OrElse CellAddressPattern.IsMatch(name) OrElse
                            name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) OrElse
                            name.Equals("FALSE", StringComparison.OrdinalIgnoreCase) OrElse Not names.Add(name) Then
                            Throw New NotSupportedException("Unsupported or repeated LET name " & name & ".")
                        End If
                        AddStoragePrefix(nameIndex, "_xlpm.")
                        Expect(",")
                        Dim value As FormulaExpression
                        If Current = "," Then
                            value = Function(calculation, formulaCell) Nothing
                        Else
                            value = ParseExpression(1)
                        End If
                        Expect(",")
                        Dim key As New Object()
                        bindings.Add((key, value))
                        _localNames(name) = key
                    Loop While _position + 1 < _tokens.Count AndAlso _tokens(_position + 1) = ","

                    Dim result = ParseExpression(1)
                    Expect(")")
                    Return Function(calculation, formulaCell) calculation.EvaluateLet(bindings, result, formulaCell)
                Finally
                    _localNames = outerNames
                End Try
            End Function

            Private Shared Function LocalName(token As String) As String
                Const localPrefix As String = "_xlpm."
                Return If(token.StartsWith(localPrefix, StringComparison.OrdinalIgnoreCase), token.Substring(localPrefix.Length), token)
            End Function

            Private Function ParseReferenceOrName(sheetName As String, token As String, workbookIndex As Integer?) As FormulaExpression
                If IsBrokenReference(token) Then Return BrokenReferenceExpression()
                If IsTableSelector(Current) Then Return ParseTableReference(token, Consume(), sheetName, workbookIndex)
                If workbookIndex.HasValue AndAlso sheetName Is Nothing Then
                    Throw New NotSupportedException("External defined names are outside the supported calculation scope.")
                End If
                If CellAddressPattern.IsMatch(token) Then Return ParseReference(sheetName, token, workbookIndex)
                Dim wholeAxis = TryParseWholeAxis(sheetName, token, workbookIndex)
                If wholeAxis IsNot Nothing Then Return wholeAxis
                If workbookIndex.HasValue Then Throw New NotSupportedException("External defined names are outside the supported calculation scope.")
                Return Function(calculation, formulaCell) calculation.EvaluateDefinedName(token, sheetName, formulaCell)
            End Function

            Private Shared Function IsTableSelector(token As String) As Boolean
                Return token IsNot Nothing AndAlso token(0) = "["c AndAlso token(token.Length - 1) = "]"c
            End Function

            Private Shared Function ParseTableReference(name As String, selector As String, sheetName As String,
                                                         workbookIndex As Integer?) As FormulaExpression
                Dim reference = StructuredTableReference.Parse(selector)
                Return Function(calculation, formulaCell) calculation.EvaluateStructuredReference(name, reference, sheetName, formulaCell, workbookIndex)
            End Function

            Private Function TryParseWholeAxis(sheetName As String, first As String, workbookIndex As Integer?) As FormulaExpression
                If Current <> ":" Then Return Nothing
                Dim columns = WholeColumnAddress.IsMatch(first)
                If Not columns AndAlso Not WholeRowAddress.IsMatch(first) Then Return Nothing
                Expect(":")
                Dim last = Consume()
                If columns AndAlso IsBrokenReference(last) Then Return Function(calculation, formulaCell) New FormulaError("#NAME?")
                Dim pattern = If(columns, WholeColumnAddress, WholeRowAddress)
                If Not pattern.IsMatch(last) Then Throw New NotSupportedException("Invalid whole-row or whole-column reference.")
                If _requireAbsoluteReferences AndAlso (first(0) <> "$"c OrElse last(0) <> "$"c) Then
                    Throw New NotSupportedException("Relative references inside a defined name are outside the supported calculation scope.")
                End If

                Dim firstName = first.Replace("$", "")
                Dim lastName = last.Replace("$", "")
                Dim firstCell = New ExcelCell(Nothing, If(columns, firstName & "1", "A" & firstName), ExcelCell.ValueTypes.All)
                Dim lastCell = New ExcelCell(Nothing, If(columns, lastName & "1048576", "XFD" & lastName), ExcelCell.ValueTypes.All)
                ValidateCoordinates(firstCell.RowIndex, firstCell.ColumnIndex)
                ValidateCoordinates(lastCell.RowIndex, lastCell.ColumnIndex)
                Return Function(calculation, formulaCell) New FormulaArea(If(sheetName, formulaCell.SheetName), firstCell, lastCell, workbookIndex)
            End Function

            Private Function ParseReference(sheetName As String, first As String, workbookIndex As Integer?) As FormulaExpression
                Dim start = ParseAddress(first)
                Dim finish = start
                If Current = ":" AndAlso _position + 1 < _tokens.Count Then
                    Dim last = _tokens(_position + 1)
                    Dim after = If(_position + 2 < _tokens.Count, _tokens(_position + 2), Nothing)
                    If IsBrokenReference(last) OrElse (CellAddressPattern.IsMatch(last) AndAlso after <> "!" AndAlso
                        (after <> "(" OrElse _spaceBeforeToken.Contains(_position + 2)) AndAlso Not IsTableSelector(after)) Then
                        _position += 2
                        If IsBrokenReference(last) Then Return Function(calculation, formulaCell) New FormulaError("#REF!")
                        finish = ParseAddress(last)
                    End If
                End If
                Return Function(calculation, formulaCell) New FormulaArea(If(sheetName, formulaCell.SheetName), start, finish, workbookIndex)
            End Function

            Private Shared Function IsBrokenReference(token As String) As Boolean
                If Not token.StartsWith("#REF!", StringComparison.OrdinalIgnoreCase) Then Return False
                Dim suffix = token.Substring(5)
                Return suffix.Length = 0 OrElse CellAddressPattern.IsMatch(suffix) OrElse WholeColumnAddress.IsMatch(suffix) OrElse WholeRowAddress.IsMatch(suffix)
            End Function

            Private Function BrokenReferenceExpression() As FormulaExpression
                If Match(":") Then
                    Dim last = Consume()
                    If Not IsBrokenReference(last) AndAlso Not CellAddressPattern.IsMatch(last) AndAlso Not WholeColumnAddress.IsMatch(last) AndAlso Not WholeRowAddress.IsMatch(last) Then
                        Throw New NotSupportedException("Unsupported end of a broken worksheet reference.")
                    End If
                End If
                Return Function(calculation, formulaCell) New FormulaError("#REF!")
            End Function

            Private Function ParseAddress(token As String) As ExcelCell
                If Not CellAddressPattern.IsMatch(token) Then Throw New NotSupportedException("Unsupported worksheet reference or name " & token & ".")
                If _requireAbsoluteReferences AndAlso token.Count(Function(character) character = "$"c) <> 2 Then
                    Throw New NotSupportedException("Relative references inside a defined name are outside the supported calculation scope.")
                End If
                Dim cell = New ExcelCell(Nothing, token.Replace("$", ""), ExcelCell.ValueTypes.All)
                ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
                Return cell
            End Function

            Private Function ParseFunction(name As String) As FormulaExpression
                Dim nameIndex = _position - 2
                Dim groupingPosition = -1
                Select Case name.ToUpperInvariant()
                    Case "GROUPBY", "_XLFN.GROUPBY" : groupingPosition = 2
                    Case "PIVOTBY", "_XLFN.PIVOTBY" : groupingPosition = 3
                End Select
                Dim arguments = ParseArguments(allowNativeCallback:=IsLambdaArrayFunctionName(name), groupingPosition:=groupingPosition)
                Dim binding As Object = Nothing
                If _localNames IsNot Nothing AndAlso _localNames.TryGetValue(LocalName(name), binding) AndAlso
                    _storagePrefixes IsNot Nothing AndAlso Not CatalogFunctionNames.Value.Contains(name) Then
                    AddStoragePrefix(nameIndex, "_xlpm.")
                End If
                Return Function(calculation, formulaCell) calculation.EvaluateFunction(name, arguments, formulaCell, binding)
            End Function

            Friend Shared Function IsCatalogFunction(name As String) As Boolean
                Return CatalogFunctionNames.Value.Contains(name)
            End Function

            Private Shared Function ReadCatalogFunctionNames() As HashSet(Of String)
                Dim names As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                Using stream = GetType(OpenXmlExcelDataOperations).Assembly.GetManifestResourceStream("CompuMaster.Excel.OpenXml.ExcelFunctionCatalog.csv")
                    Using reader As New StreamReader(stream)
                        reader.ReadLine() ' Column headings.
                        While Not reader.EndOfStream
                            Dim line = reader.ReadLine()
                            Dim nameEnd = line.IndexOf(""""c, 1)
                            names.Add(line.Substring(1, nameEnd - 1))
                        End While
                    End Using
                End Using
                Return names
            End Function

            Private Function ParseArguments(Optional allowNativeCallback As Boolean = False, Optional groupingPosition As Integer = -1) As List(Of FormulaExpression)
                Dim arguments As New List(Of FormulaExpression)
                If Not Match(")") Then
                    Do
                        If Current = "," OrElse Current = ")" Then
                            arguments.Add(OmittedFormulaArgument)
                        ElseIf allowNativeCallback AndAlso _position + 1 < _tokens.Count AndAlso _tokens(_position + 1) = ")" AndAlso
                            NativeLambdaFunctions.Contains(NativeLambdaName(Current)) AndAlso
                            (_localNames Is Nothing OrElse Not _localNames.ContainsKey(LocalName(Current))) Then
                            AddStoragePrefix(_position, "_xleta.")
                            Dim callback As New FormulaLambda(NativeLambdaName(Consume()))
                            arguments.Add(Function(calculation, formulaCell) callback)
                        Else
                            Dim before = _bareGroupingLambda
                            _bareGroupingLambda = before OrElse arguments.Count = groupingPosition
                            Try
                                arguments.Add(ParseExpression(1))
                            Finally
                                _bareGroupingLambda = before
                            End Try
                        End If
                    Loop While Match(",")
                    Expect(")")
                End If
                Return arguments
            End Function

            Private Shared Function NativeLambdaName(token As String) As String
                Const prefix As String = "_xleta."
                Return If(token.StartsWith(prefix, StringComparison.OrdinalIgnoreCase), token.Substring(prefix.Length), token)
            End Function

            Private Function ParseLambda() As FormulaExpression
                Dim outer = _localNames
                _localNames = If(outer Is Nothing, New Dictionary(Of String, Object)(StringComparer.OrdinalIgnoreCase),
                                 New Dictionary(Of String, Object)(outer, StringComparer.OrdinalIgnoreCase))
                Dim parameters As New List(Of Object)
                Dim requiredParameterCount = 0
                Const optionalPrefix As String = "_xlop."
                Dim names As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                Try
                    While _position + 1 < _tokens.Count AndAlso _tokens(_position + 1) = ","
                        Dim nameIndex = _position
                        Dim token = Consume()
                        Dim optionalParameter = token.StartsWith(optionalPrefix, StringComparison.OrdinalIgnoreCase)
                        Dim name = If(optionalParameter, token.Substring(optionalPrefix.Length), LocalName(token))
                        If Not IsValidDefinedNameToken(name) OrElse CellAddressPattern.IsMatch(name) OrElse
                            name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) OrElse name.Equals("FALSE", StringComparison.OrdinalIgnoreCase) OrElse
                            Not names.Add(name) Then Throw New NotSupportedException("Unsupported or repeated LAMBDA parameter " & name & ".")
                        If Not optionalParameter Then
                            requiredParameterCount = parameters.Count + 1
                            AddStoragePrefix(nameIndex, "_xlpm.")
                        End If
                        Expect(",")
                        Dim key As New Object()
                        parameters.Add(key)
                        _localNames(name) = key
                    End While
                    Dim body = ParseExpression(1)
                    Expect(")")
                    Return Function(calculation, formulaCell) calculation.CaptureFormulaLambda(parameters, requiredParameterCount, body)
                Finally
                    _localNames = outer
                End Try
            End Function

            Private Shared Function UnaryExpression(operation As String, argument As FormulaExpression) As FormulaExpression
                Return Function(calculation, formulaCell) calculation.EvaluateUnary(operation, calculation.EvaluateOperatorOperand(argument, formulaCell))
            End Function

            Private Shared Function RangeExpression(left As FormulaExpression, right As FormulaExpression) As FormulaExpression
                Return Function(calculation, formulaCell) calculation.EvaluateReferenceRange(left, right, formulaCell)
            End Function

            Private Shared Function BinaryExpression(operation As String, left As FormulaExpression, right As FormulaExpression) As FormulaExpression
                Return Function(calculation, formulaCell) calculation.EvaluateBinary(operation,
                    calculation.EvaluateOperatorOperand(left, formulaCell), calculation.EvaluateOperatorOperand(right, formulaCell),
                    adjustCancellation:=calculation.IsAtCellExpressionRoot)
            End Function

            Private Shared Function OperatorPrecedence(operation As String) As Integer
                Select Case operation
                    Case "=", "<>", "<", "<=", ">", ">=" : Return 1
                    Case "&" : Return 2
                    Case "+", "-" : Return 3
                    Case "*", "/" : Return 4
                    Case "^" : Return 5
                    Case "%" : Return 6
                    Case ":" : Return 8
                    Case Else : Return 0
                End Select
            End Function
        End Class

    End Class

End Namespace
