Imports System.Globalization
Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

<TestFixture>
Public Class OpenXmlFormulaCalculationTest

    Private Const SheetName As String = "Grid"

    Private Shared Function Options(Optional calculateOnOpen As Boolean = False) As ExcelDataOperationsOptions
        Return New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = Not calculateOnOpen
        }
    End Function

    ' These results include operator precedence and coercion cases checked against Microsoft Excel.
    <TestCase("=-2^2+2^3^2", 68.0)>
    <TestCase("=(2+3)*4-50%", 19.5)>
    <TestCase("=2^-2", 0.25)>
    <TestCase("=4/2+1.5E+1", 17.0)>
    <TestCase("=ABS(-4)", 4.0)>
    <TestCase("=SUM(""2"",TRUE,3)", 6.0)>
    <TestCase("=COUNT(#DIV/0!,2)", 1.0)>
    <TestCase("=SUM(IF(TRUE,'Input''s data'!A3,1))", 0.0)>
    <TestCase("=COUNT(IF(TRUE,'Input''s data'!A3,1))", 0.0)>
    <TestCase("=IF(TRUE,,3)", 0.0)>
    <TestCase("=IF(,1,2)", 2.0)>
    <TestCase("=IF(FALSE,A1,7)", 7.0)>
    <TestCase("=1<>2", True)>
    <TestCase("=IF(FALSE,3)", False)>
    <TestCase("=""a""=""A""", True)>
    <TestCase("=""a""""b""&TRUE", "a""bTRUE")>
    <TestCase("=1/0", "#DIV/0!")>
    <TestCase("=0^0", "#NUM!")>
    <TestCase("=IF(""1"",1,2)", "#VALUE!")>
    Public Sub CalculatesScalarFormulasThroughExplicitLookup(formula As String, expected As Object)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(),
                                                          formulaEvaluationCulture:=CultureInfo.InvariantCulture)
            workbook.WriteCellFormula(SheetName, 0, 0, formula, immediatelyCalculateCellValue:=False)
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, 0), [Is].True)
            Assert.That(ReadResult(workbook, "A1", FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(expected))
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <Test>
    Public Sub RecalculatesLookupsInCellsStoredAsSharedStrings()
        Using stream As New MemoryStream()
            Dim bytes = CreateWorkbook()
            stream.Write(bytes, 0, bytes.Length)
            stream.Position = 0
            Using document = SpreadsheetDocument.Open(stream, True)
                Dim part = document.WorkbookPart
                Dim strings = part.AddNewPart(Of SharedStringTablePart)()
                strings.SharedStringTable = New SharedStringTable(
                    New SharedStringItem(New Text("Second")), New SharedStringItem(New Text("First")))
                Dim sheet = part.Workbook.Sheets.Elements(Of Sheet)().First()
                Dim grid = DirectCast(part.GetPartById(sheet.Id.Value), WorksheetPart)
                Dim data = grid.Worksheet.GetFirstChild(Of SheetData)()
                data.GetFirstChild(Of Row)().Append(New Cell With {.CellReference = "B1",
                    .DataType = CellValues.SharedString, .CellValue = New CellValue("1")})
                data.Append(New Row(New Cell With {.CellReference = "B2",
                    .DataType = CellValues.SharedString, .CellValue = New CellValue("0")}) With {.RowIndex = 2UI})
            End Using

            Using workbook As New OpenXmlExcelDataOperations(stream.ToArray(), Options())
                workbook.WriteCellFormula(SheetName, 0, 2, "MATCH(""Second"",B1:B2,0)", False)
                workbook.WriteCellFormula(SheetName, 1, 2, "INDEX(B1:B2,1)", False)
                workbook.RecalculateAll()
                Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(2.0))
                Assert.That(ReadResult(workbook, "C2"), [Is].EqualTo("First"))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub EvaluatesQuotedAndUnquotedThreeDimensionalReferencesInWorkbookOrder()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 1, "SUM('Grid:Input''s data'!A1)", False)
            workbook.WriteCellFormula(SheetName, 0, 2, "SUM('Input''s data':Grid!A1:A2)", False)
            workbook.WriteCellFormula(SheetName, 0, 3, "SUM('Input''s data':'Grid'!A1)", False)
            workbook.WriteCellFormula(SheetName, 0, 4, "SUM(A1:A2 A1:B1)", False)
            workbook.WriteCellFormula(SheetName, 0, 5, "SUM(A1:B1 A3:B3)", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(7.0))
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(15.0))
            Assert.That(ReadResult(workbook, "D1"), [Is].EqualTo("#NAME?"))
            Assert.That(ReadResult(workbook, "E1"), [Is].EqualTo(3.0))
            Assert.That(ReadResult(workbook, "F1"), [Is].EqualTo("#NULL!"))
        End Using
    End Sub

    <Test>
    Public Sub RetainsCircularFormulaResultsOnlyWhenRequestedAndReportsMissingCaches()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellValue(SheetName, 0, 3, 0)
            workbook.WriteCellFormula(SheetName, 0, 0, "IF(D1=0,84,B1+1)", False)
            workbook.WriteCellFormula(SheetName, 0, 1, "A1+9", False)
            workbook.WriteCellFormula(SheetName, 0, 2, "A1+B1+D1", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(84.0))
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(177.0))

            workbook.WriteCellValue(SheetName, 0, 3, 1)
            workbook.WriteCellFormula(SheetName, 0, 4, "E1+1", False)
            Assert.Throws(Of CircularReferenceException)(AddressOf workbook.RecalculateAll)
            Dim trace = workbook.RecalculateAll(OpenXmlExternalReferenceMode.PreferOpenWorkbooks,
                                                OpenXmlCalculationCompatibility.PreserveCircularResults)
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(84.0))
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(93.0))
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(178.0))
            Assert.That(ReadResult(workbook, "E1"), [Is].EqualTo(String.Empty))
            Assert.That(trace.Where(Function(item) item.Source = OpenXmlExternalFormulaCacheSource.CircularFormulaResult).Count(), [Is].EqualTo(2))
            Assert.That(trace.Single(Function(item) item.Source = OpenXmlExternalFormulaCacheSource.CircularFormulaWithoutResult).Cell, Does.EndWith("!E1"))
            Assert.That(trace.Any(Function(item) item.Cell.EndsWith("!C1", StringComparison.Ordinal) AndAlso item.Source = OpenXmlExternalFormulaCacheSource.Precedent), [Is].True)
            Assert.That(workbook.RecalculationRequired, [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub RetainsEveryCachedMemberOfALongDeferredCycle()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            Const length = 25
            workbook.WriteCellValue(SheetName, 0, 1, 0)
            For row = 1 To length - 1
                workbook.WriteCellFormula(SheetName, row - 1, 0, "A" & (row + 1).ToString(CultureInfo.InvariantCulture) & "+1", False)
            Next
            workbook.WriteCellFormula(SheetName, length - 1, 0, "IF(B1=0,1,A1+1)", False)
            workbook.RecalculateAll()

            workbook.WriteCellValue(SheetName, 0, 1, 1)
            Dim trace = workbook.RecalculateAll(OpenXmlExternalReferenceMode.PreferOpenWorkbooks, OpenXmlCalculationCompatibility.PreserveCircularResults)
            Assert.That(trace.Where(Function(item) item.Source = OpenXmlExternalFormulaCacheSource.CircularFormulaResult).Count(), [Is].EqualTo(length))
            For row = 1 To length
                Dim address = "A" & row.ToString(CultureInfo.InvariantCulture)
                Assert.That(ReadResult(workbook, address), [Is].EqualTo(CDbl(length - row + 1)), address)
            Next
        End Using
    End Sub

    <Test>
    Public Sub UnknownFunctionCanProduceAWorksheetErrorWithoutHidingUnimplementedExcelFunctions()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, "UnregisteredFunction(1)", False)
            workbook.WriteCellFormula(SheetName, 0, 1, "IFERROR(_xll.UnregisteredFunction(),7)", False)
            Assert.Throws(Of FormulaComplexityNotSupportedException)(AddressOf workbook.RecalculateAll)
            Const policy = OpenXmlExternalReferenceMode.PreferOpenWorkbooks
            Const compatibility = OpenXmlCalculationCompatibility.ExcelWorksheetErrors
            workbook.RecalculateAll(policy, compatibility)
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo("#NAME?"))
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(7.0))

            workbook.WriteCellFormula(SheetName, 0, 0, "FORECAST.ETS(4,{1,2,3},{1,2,3})", False)
            Assert.That(Assert.Throws(Of FormulaComplexityNotSupportedException)(
                Sub() workbook.RecalculateAll(policy, compatibility)).Message, Does.Contain("FORECAST.ETS"))
        End Using
    End Sub

    <Test>
    Public Sub WorksheetErrorModeFollowsExcelForStoredConcatNames()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, "CONCAT(""alpha"",""beta"")", False)
            workbook.WriteCellFormula(SheetName, 1, 0, "_xlfn.CONCAT(""gamma"",""delta"")", False)
            workbook.WriteCellFormula(SheetName, 2, 0, "IFERROR(CONCAT(""one"",""two""),""fallback"")", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo("alphabeta"))

            workbook.RecalculateAll(OpenXmlExternalReferenceMode.PreferOpenWorkbooks, OpenXmlCalculationCompatibility.ExcelWorksheetErrors)
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo("#NAME?"))
            Assert.That(ReadResult(workbook, "A2"), [Is].EqualTo("gammadelta"))
            Assert.That(ReadResult(workbook, "A3"), [Is].EqualTo("fallback"))
        End Using
    End Sub

    <Test>
    Public Sub SparseXLookupFindsTextAndBlankKeysWithoutMaterializingFullColumns()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellValue(SheetName, 0, 1, "alpha")
            workbook.WriteCellValue(SheetName, 6, 1, "gamma")
            workbook.WriteCellValue(SheetName, 1, 2, 23)
            workbook.WriteCellValue(SheetName, 6, 2, 59)
            workbook.WriteCellFormula(SheetName, 0, 0, "XLOOKUP(""g*"",B:B,C:C,-1,2)", False)
            workbook.WriteCellFormula(SheetName, 1, 0, "XLOOKUP(D1,B:B,C:C,-1)", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(59.0))
            Assert.That(ReadResult(workbook, "A2"), [Is].EqualTo(23.0))
        End Using
    End Sub

    <Test>
    Public Sub EvaluatesWholeColumnExpressionsAndRetainsOriginalLookupPositions()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellValue(SheetName, 0, 5, "keep")
            workbook.WriteCellValue(SheetName, 3, 5, "skip")
            workbook.WriteCellValue(SheetName, 499, 5, "keep")
            workbook.WriteCellValue(SheetName, 0, 6, 3)
            workbook.WriteCellValue(SheetName, 3, 6, 100)
            workbook.WriteCellValue(SheetName, 499, 6, 4)
            workbook.WriteCellFormula(SheetName, 0, 1, "SUMPRODUCT((F:F=""keep"")*G:G)", False)
            workbook.WriteCellFormula(SheetName, 0, 2, "LOOKUP(2,1/(F:F<>""""),G:G)", False)
            workbook.WriteCellFormula(SheetName, 0, 3, "SUMPRODUCT((F:F=""keep"")*(MONTH(G:G)=1))", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(7.0))
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(4.0))
            Assert.That(ReadResult(workbook, "D1"), [Is].EqualTo(2.0))
        End Using
    End Sub

    <TestCase(True)>
    <TestCase(False)>
    Public Sub ReadsPivotValuesByMonthNumberAndByReportFilterArea(hasAmount As Boolean)
        Using stream As New MemoryStream()
            Dim bytes = CreateWorkbook()
            stream.Write(bytes, 0, bytes.Length)
            stream.Position = 0
            Using document = SpreadsheetDocument.Open(stream, True)
                Dim book = document.WorkbookPart
                Dim sheet = book.Workbook.Sheets.Elements(Of Sheet)().First()
                Dim grid = DirectCast(book.GetPartById(sheet.Id.Value), WorksheetPart)
                If hasAmount Then
                    grid.Worksheet.GetFirstChild(Of SheetData)().Append(New Row(
                        New Cell With {.CellReference = "C6", .CellValue = New CellValue("789")}) With {.RowIndex = 6UI})
                End If
                Dim pivot = grid.AddNewPart(Of PivotTablePart)()
                pivot.PivotTableDefinition = New PivotTableDefinition(<![CDATA[<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="SeasonalPivot" cacheId="1" dataCaption="Values">
  <location ref="B4:C6" firstHeaderRow="1" firstDataRow="2" firstDataCol="1" rowPageCount="1" colPageCount="1"/>
  <pivotFields count="3"><pivotField axis="axisCol"><items count="1"><item x="1"/></items></pivotField><pivotField dataField="1"/><pivotField axis="axisPage"/></pivotFields>
  <colFields count="1"><field x="0"/></colFields><colItems count="1"><i><x v="0"/></i></colItems>
  <pageFields count="1"><pageField fld="2"/></pageFields>
  <dataFields count="1"><dataField name="Total" fld="1"/></dataFields>
</pivotTableDefinition>]]>.Value)
                Dim cache = pivot.AddNewPart(Of PivotTableCacheDefinitionPart)()
                cache.PivotCacheDefinition = New PivotCacheDefinition(<![CDATA[<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="Input's data"/></cacheSource>
  <cacheFields count="3"><cacheField name="Month"><fieldGroup base="0"><rangePr groupBy="months"/><groupItems count="14"><s v="Earlier"/><s v="Jan"/><s v="Feb"/><s v="Mar"/><s v="Apr"/><s v="May"/><s v="Jun"/><s v="Jul"/><s v="Aug"/><s v="Sep"/><s v="Oct"/><s v="Nov"/><s v="Dec"/><s v="Later"/></groupItems></fieldGroup></cacheField>
  <cacheField name="Revenue"/><cacheField name="Region"/></cacheFields>
</pivotCacheDefinition>]]>.Value)
            End Using

            Using workbook As New OpenXmlExcelDataOperations(stream.ToArray(), Options())
                workbook.WriteCellFormula(SheetName, 0, 4, "GETPIVOTDATA(""Total"",B3,""Month"",1)", False)
                workbook.WriteCellFormula(SheetName, 1, 4, "GETPIVOTDATA(""Total"",B4,""Month"",""Jan"")", False)
                workbook.WriteCellFormula(SheetName, 2, 4, "GETPIVOTDATA(""Total"",B3,""Month"",13)", False)
                workbook.WriteCellFormula(SheetName, 3, 4, "GETPIVOTDATA(""Total"",C7,""Month"",1)", False)
                workbook.RecalculateAll()
                Dim expected = If(hasAmount, 789.0, 0.0)
                Assert.That(ReadResult(workbook, "E1"), [Is].EqualTo(expected))
                Assert.That(ReadResult(workbook, "E2"), [Is].EqualTo(expected))
                Assert.That(ReadResult(workbook, "E3"), [Is].EqualTo("#REF!"))
                Assert.That(ReadResult(workbook, "E4"), [Is].EqualTo("#REF!"))
            End Using
        End Using
    End Sub

    <TestCase("SUM(A1,#REF!,A2)", "#REF!")>
    <TestCase("SUM(A1:A2,1/0,NA())", "#DIV/0!")>
    <TestCase("SUM(A1,A2)", "#N/A")>
    <TestCase("SUM(A1,NA(),#REF!)", "#N/A")>
    <TestCase("AVERAGE(A1,#REF!)", "#REF!")>
    <TestCase("MIN(A1,#REF!)", "#REF!")>
    <TestCase("PRODUCT(A1,#REF!)", "#REF!")>
    Public Sub AggregatesPreferDirectArgumentErrorsOverErrorsInReferencedCells(formula As String, expected As String)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, "NA()", False)
            workbook.WriteCellFormula(SheetName, 1, 0, "1/0", False)
            workbook.WriteCellFormula(SheetName, 0, 1, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase(">3,0%", 3.0)>
    <TestCase(">3.0%", 0.0)>
    <TestCase(">=1%", 4.0)>
    Public Sub CriteriaUseLocalizedPercentageText(criteria As String, expected As Double)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(), formulaEvaluationCulture:=CultureInfo.GetCultureInfo("de-DE"))
            Dim data = {0.01, 0.031, 0.04, 0.1}
            For row = 0 To data.Length - 1
                workbook.WriteCellValue(SheetName, row, 1, data(row))
            Next
            workbook.WriteCellFormula(SheetName, 0, 2, "COUNTIF(B1:B4,""" & criteria & """)", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("aaa", "Sa")>
    <TestCase("aaaa", "Samstag")>
    <TestCase("aaaaa", "Samstag")>
    <TestCase("ÅÅÅÅ-MM-DD", "Samstag-11-DD")>
    <TestCase("ååå", "Sa")>
    <TestCase("ÅÅ", "ÅÅ")>
    <TestCase("M/D/YY", "11/D/YY")>
    <TestCase("MM/TT/JJJJ", "11/28/2026")>
    <TestCase("mmmm, yyyy", "00, yyyy")>
    <TestCase("mmmm, jjjj", "00, 2026")>
    Public Sub TextUsesLocalizedDateTokensAndPreservesSeparators(mask As String, expected As String)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(), formulaEvaluationCulture:=CultureInfo.GetCultureInfo("de-DE"))
            workbook.WriteCellFormula(SheetName, 0, 0, "TEXT(DATE(2026,11,28),""" & mask & """)", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("B1:B2", "=@B1:B2")>
    <TestCase("B1:B2+B1:B2", "=@B1:B2+@B1:B2")>
    <TestCase("-B1:B2", "=-@B1:B2")>
    <TestCase("_xlfn.SINGLE((B1:B2))", "=@(B1:B2)")>
    <TestCase("_xlfn.SINGLE(1+2)", "=@(1+2)")>
    <TestCase("_xlfn.SINGLE(INDEX(B1:B2,0))", "=@INDEX(B1:B2;0)")>
    Public Sub FormulaTextDisplaysImplicitIntersectionAsExcelDoes(formula As String, expected As String)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(), formulaEvaluationCulture:=CultureInfo.GetCultureInfo("de-DE"))
            workbook.WriteCellValue(SheetName, 0, 1, 10)
            workbook.WriteCellValue(SheetName, 1, 1, 20)
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.WriteCellFormula(SheetName, 0, 2, "FORMULATEXT(A1)", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("FORECAST.ETS", "FORECAST.ETS(4,{1,2,3},{1,2,3})")>
    <TestCase("FORECAST.ETS.CONFINT", "FORECAST.ETS.CONFINT(4,{1,2,3},{1,2,3})")>
    <TestCase("FORECAST.ETS.SEASONALITY", "FORECAST.ETS.SEASONALITY({1,2,3},{1,2,3})")>
    <TestCase("FORECAST.ETS.STAT", "FORECAST.ETS.STAT({1,2,3},{1,2,3},1)")>
    Public Sub DeferredEtsFunctionsRaiseEvenWhenUnknownNamesUseWorksheetErrors(name As String, formula As String)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            Dim failure = Assert.Throws(Of FormulaComplexityNotSupportedException)(
                Sub() workbook.RecalculateAll(OpenXmlExternalReferenceMode.PreferOpenWorkbooks, OpenXmlCalculationCompatibility.ExcelWorksheetErrors))
            Assert.That(failure.Message, Does.Contain("The function " & name & " is not yet implemented"))
        End Using
    End Sub

    <TestCase("FIXED(1234.56,,TRUE)", "1234,56")>
    <TestCase("FIXED(1234.56,,FALSE)", "1.234,56")>
    <TestCase("FIXED(1234.56,B1,TRUE)", "1235")>
    <TestCase("FIXED(1234.56,,)", "1.234,56")>
    <TestCase("TEXT(321.56,""#,.00 """"USD"""""")", "321,56 USD")>
    <TestCase("TEXT(321.56,""$ #,##0.00"")", "$ 321,56000")>
    <TestCase("TEXT(-321.56,""#,##0.00;[Rot]-#,##0.00"")", "-321,56000")>
    <TestCase("TEXT(321.56,""#,##0.00;[Red]-#,##0.00"")", "#VALUE!")>
    <TestCase("TEXT(-321.56,""0;[Farbe4]-0"")", "-322")>
    <TestCase("TEXT(-12,B1)", "-")>
    <TestCase("TEXT(12,"""")", "")>
    <TestCase("ADDRESS(2,3,3,TRUE,""[NewBook.xlsx]Summary"")", "[NewBook.xlsx]Summary!$C2")>
    <TestCase("ADDRESS(2,3,3,TRUE,""[New Book.xlsx]Summary"")", "'[New Book.xlsx]Summary'!$C2")>
    <TestCase("TEXT(""4/7/2026"",""mm/dd/yy"")", "00/dd/yy")>
    <TestCase("TEXT(""4/7/2026 "",""0"")", "46207")>
    <TestCase("TEXT("" 4/7/2026"",""0"")", " 4/7/2026")>
    <TestCase("TEXT(""15:20"",""mm/dd/yy"")", "20/dd/yy")>
    <TestCase("TEXT(""word"",""mm/dd/yy"")", "word")>
    <TestCase("TEXT(45658.234,""d, yyyy"")", "d45658, yyyy")>
    <TestCase("TEXT(-42.6,""d, yyyy"")", "-d43, yyyy")>
    <TestCase("TEXT(0.234,""d, yyyy"")", "d, yyyy")>
    <TestCase("TEXT(2.5,""d,y"")", "d3,y")>
    <TestCase("AND(""WAHR"")", True)>
    <TestCase("AND(""FALSCH"",TRUE)", False)>
    <TestCase("AND(""TRUE"")", "#VALUE!")>
    <TestCase("AND(""x"",1)", True)>
    <TestCase("AND(""x"")", "#VALUE!")>
    <TestCase("AND(""x"",NA())", "#N/A")>
    <TestCase("OR(""WAHR"",FALSE)", True)>
    <TestCase("OR(""TRUE"",FALSE)", False)>
    Public Sub FormulasUseLocalizedTextAndOmittedArgumentsLikeExcel(formula As String, expected As Object)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(), formulaEvaluationCulture:=CultureInfo.GetCultureInfo("de-DE"))
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("DATEVALUE(""2/2025"")", 45689.0)>
    <TestCase("DATEVALUE(""02.2025"")", 45689.0)>
    <TestCase("DATEVALUE(""2-1925"")", 9164.0)>
    <TestCase("DATEVALUE(""2/2025 10:00"")", 45689.0)>
    <TestCase("DATEVALUE(""2025/02"")", "#VALUE!")>
    <TestCase("DATEVALUE(""2/2025/3"")", "#VALUE!")>
    <TestCase("DATEVALUE(""2/025"")", "#VALUE!")>
    <TestCase("DATEVALUE(""13/2025"")", "#VALUE!")>
    <TestCase("(-32)^(1/5)", -2.0)>
    <TestCase("POWER(-32,-0.2)", -0.5)>
    <TestCase("POWER(-8,0.333333333333333)", -2.0)>
    <TestCase("(-32)^(2/5)", "#NUM!")>
    <TestCase("POWER(-32,0.200000000000001)", "#NUM!")>
    Public Sub DateTextAndOddRootsFollowExcel(formula As String, expected As Object)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(), formulaEvaluationCulture:=CultureInfo.GetCultureInfo("de-DE"))
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            If TypeOf expected Is Double Then
                Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected).Within(0.0000000000001))
            Else
                Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
            End If
        End Using
    End Sub

    <TestCase("ROUND(125.26,1)", 125.3)>
    <TestCase("ROUNDDOWN(125.36,1)", 125.3)>
    <TestCase("ROUNDUP(125.26,1)", 125.3)>
    <TestCase("TRUNC(125.36,1)", 125.3)>
    <TestCase("ROUND(6980.688,2)", 6980.69)>
    <TestCase("ROUND((1E21+131072),2)", 1.0E21)>
    <TestCase("1.06^6", 1.4185191122560006)>
    <TestCase("0.38^2.19", 0.12015063671096292)>
    <TestCase("0.24^(1/3)", 0.6214465011907717)>
    <TestCase("0.8^1.5", 0.7155417527999327)>
    <TestCase("POWER(2,0.5)", 1.4142135623730951)>
    <TestCase("EXP(0.29546532)", 1.3437514876747316)>
    <TestCase("EXP(-0.3548696)", 0.7012648821872586)>
    <TestCase("EXP(-0.44401114)", 0.6414582749423344)>
    <TestCase("1.03^(-19)", 0.570286026811925)>
    <TestCase("POWER(-1.04,-11)", -0.6495809315632679)>
    Public Sub MatchesExcelRoundingAndPowersAtBinaryPrecision(formula As String, expected As Double)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <Test>
    Public Sub ChangeOfLogarithmBaseMatchesExcelWithinTwoUlps()
        Const expected As Double = 3.1187254842310623
        ' The runtime logarithms can differ slightly between platforms before the division.
        Dim upper = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(expected) + 2)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, "LOG(0.2367)/LOG(0.63)", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected).Within(upper - expected))
        End Using
    End Sub

    <TestCase("COMBIN(B1:B2,2)", 21.0, 1)>
    <TestCase("FACT(B1:B2)", "#VALUE!", 3)>
    <TestCase("CEILING(B1:B2,5)", 10.0, 1)>
    <TestCase("DOLLAR(B1:B2)", "7,00 €", 1)>
    <TestCase("ISNONTEXT(B3:B4)", True, 0)>
    <TestCase("OFFSET(B1,C1:C2,0)", 7.0, 1)>
    <TestCase("EVEN(""2026-03-10"")", 46092.0, 1)>
    <TestCase("LARGE(""2026-03-10"",1)", 46091.0, 1)>
    <TestCase("SUM(""2026-03-10"",1)", 46092.0, 1)>
    Public Sub ScalarArgumentsUseExcelLegacyIntersectionAndCoercion(formula As String, expected As Object, row As Integer)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(), formulaEvaluationCulture:=CultureInfo.GetCultureInfo("de-DE"))
            workbook.WriteCellValue(SheetName, 0, 1, 5)
            workbook.WriteCellValue(SheetName, 1, 1, 7)
            workbook.WriteCellValue(SheetName, 2, 1, "text")
            workbook.WriteCellValue(SheetName, 0, 2, 0)
            workbook.WriteCellValue(SheetName, 1, 2, 1)
            workbook.WriteCellFormula(SheetName, row, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A" & (row + 1).ToString(CultureInfo.InvariantCulture)), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("VAR.S({52.625,83.875,250.625,377.875,226.5,56.75,383.375,160.625,183.625})", 15751.234809027781)>
    <TestCase("VAR.P({52.625,83.875,250.625,377.875,226.5,56.75,383.375,160.625,183.625})", 14001.097608024691)>
    <TestCase("VAR.S({1000000000,1000000001,1000000002})", 1.0)>
    <TestCase("FV(2.9,10,25000,-34582.17,1)", 782717665.6723137)>
    <TestCase("LOOKUP(""D"",{""D"",""B"",""S"",""R"",""A""},{111,112,113,114,115})", 111.0)>
    <TestCase("HLOOKUP(""S"",{""I"",""D"",""B"",""S"",""R"",""A"",0;111,112,113,114,115,116,117},2,TRUE)", 114.0)>
    <TestCase("SEARCH(1,1E-5)", 7.0)>
    Public Sub MatchesExcelForNumericalOrderAndTextLookup(formula As String, expected As Double)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(), formulaEvaluationCulture:=CultureInfo.GetCultureInfo("de-DE"))
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("CHISQ.INV.RT(0.047,5)", 11.230313640266692, 0.00000000000002)>
    <TestCase("GAMMA.INV(0.94,3.5,2.25)", 15.232200263370569, 0.00000000000003)>
    <TestCase("PMT(0.065,18,3200000)", -306734.75309011305, 0.00000000015)>
    <TestCase("PPMT(0.065,1,18,3200000)", -98734.75309011305, 0.00000000012)>
    Public Sub MatchesExcelGammaTailsAndInstallmentPrecision(formula As String, expected As Double, tolerance As Double)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected).Within(tolerance))
        End Using
    End Sub

    <TestCase("RATE(7,,-4500,5280)", 0.023098255414671053)>
    <TestCase("RATE(7,,-5280,4500,0,0.008)", -0.022576771382820156)>
    <TestCase("RATE(7,,-4500,5280,0,10)", 0.0230982554147075)>
    Public Sub RateWithoutPaymentsUsesTheInitialGuess(formula As String, expected As Double)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected).Within(0.0000000000001))
        End Using
    End Sub

    <TestCase("NPV(6%,{4681203,2726511,-7541136,8851737,-10066849.968159})", -0.00000008873922644921069)>
    <TestCase("NPV(13%,17500001,-2900000,1800333,3827251,-992651,-33877260.267786)", 0.00000007252777572226735)>
    Public Sub NpvDiscountsTheAccumulatedValueForTheFirstPeriod(formula As String, expected As Double)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected).Within(0.000000000001))
        End Using
    End Sub


    <TestCase("XIRR({-100,101.2345},{40000,40365})", 0.012345001101493839)>
    <TestCase("XIRR({-100,101.2345},{40000,40365},0)", 0.0123449951171875)>
    <TestCase("XIRR({-100,125.12345},{40000,40365})", 0.2512345016002655)>
    <TestCase("XIRR({-100,94.2234},{40000,40365})", -0.05776599943637849)>
    <TestCase("XIRR({-100,100},{40000,40365},0.1)", 0.0000000029802322387695314)>
    Public Sub DatedReturnUsesExcelsSearchPrecision(formula As String, expected As Double)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected).Within(0.0000000000001))
        End Using
    End Sub

    <TestCase("B1/B2", "#VALUE!")>
    <TestCase("B2/B1", "#N/A")>
    <TestCase("B1&B2", "#N/A")>
    Public Sub ArithmeticCoercionReportsErrorsInOperandOrder(formula As String, expected As String)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 1, """""", False)
            workbook.WriteCellFormula(SheetName, 1, 1, "NA()", False)
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("ROUND(-0.04,0)&"":0""", "0:0")>
    <TestCase("CONCATENATE(ROUND(-0.04,0),"":0"")", "0:0")>
    <TestCase("VALUETOTEXT(-1*0)", "0")>
    Public Sub NumericZeroHasNoSignWhenConvertedToWorksheetText(formula As String, expected As String)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("AVERAGE(2,4,)", 2.0)>
    <TestCase("AVERAGE(2,4,B1)", 3.0)>
    <TestCase("MIN(2,4,)", 0.0)>
    <TestCase("MAX(-2,-4,)", 0.0)>
    <TestCase("PRODUCT(2,4,)", 8.0)>
    <TestCase("SUM(""x"",#REF!)", "#VALUE!")>
    Public Sub AggregatesDistinguishOmittedArgumentsFromBlankReferences(formula As String, expected As Object)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("SUM((B1,B2):B3)", 6.0)>
    <TestCase("SUM(B1:(B2,B3))", 6.0)>
    <TestCase("SUM((B1:B3,B2:B3) B2:B3)", 10.0)>
    <TestCase("SUM((B1:B2,B2:B3) (B1:B2,B2:B3))", 12.0)>
    <TestCase("SUM(B1:B2 (B1:B2))", 3.0)>
    <TestCase("SUM((B1,SWITCH(1,1,B2)))", 3.0)>
    <TestCase("SUM((B1,IFS(TRUE,B2)))", 3.0)>
    <TestCase("ISREF(SWITCH(1,1,B2))", True)>
    <TestCase("SUM(_xlfn.ANCHORARRAY(B4))", 60.0)>
    <TestCase("SUM(_xlfn.ANCHORARRAY(B3))", "#REF!")>
    Public Sub ReferenceOperatorsHandleMultipleAreasAndSingleCellSpills(formula As String, expected As Object)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            For row = 0 To 2
                workbook.WriteCellValue(SheetName, row, 1, row + 1)
            Next
            workbook.WriteCellFormula(SheetName, 3, 1, "SUM(60)", False)
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("LAMBDA(x,_xlop.extra,IF(ISOMITTED(extra),x,extra))(10)", 10.0)>
    <TestCase("LAMBDA(x,_xlop.extra,IF(ISOMITTED(extra),x,extra))(10,20)", 20.0)>
    <TestCase("LAMBDA(x,_xlop.extra,IF(ISOMITTED(extra),x,extra))()", "#VALUE!")>
    <TestCase("LAMBDA(x,extra,IF(ISOMITTED(extra),x,extra))(10)", "#VALUE!")>
    Public Sub LambdaAcceptsMissingTrailingParametersOnlyWhenDeclaredOptional(formula As String, expected As Object)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("abc", "0")>
    <TestCase("", "0")>
    <TestCase("100", "100")>
    Public Sub TextFormatsTheFourthSectionEvenWithoutAnAtPlaceholder(value As String, expected As String)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, "TEXT(""" & value & """,""0;;;\0"")", False)
            workbook.WriteCellFormula(SheetName, 0, 1, "TEXT(0,""0;;;\0"")", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(String.Empty))
        End Using
    End Sub

    <Test>
    Public Sub SortAndLookupEvaluateArrayArgumentsInsideScalarExpressions()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellValue(SheetName, 0, 1, 1)
            workbook.WriteCellValue(SheetName, 1, 1, 2)
            workbook.WriteCellValue(SheetName, 2, 1, 3)
            workbook.WriteCellValue(SheetName, 0, 4, "T")
            workbook.WriteCellValue(SheetName, 0, 5, "B")
            workbook.WriteCellValue(SheetName, 0, 6, "C")
            workbook.WriteCellFormula(SheetName, 0, 2, "LOOKUP(999,B1:B3/(B1:B3>1))-1", False)
            workbook.WriteCellFormula(SheetName, 0, 3, "TEXTJOIN("", "",TRUE,SORT(SUBSTITUTE(E1:G1,""T"",""A""),,1,TRUE))", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(2.0))
            Assert.That(ReadResult(workbook, "D1"), [Is].EqualTo("A, B, C"))
        End Using
    End Sub

    <Test>
    Public Sub SubtotalSkipsBothAnchorsAndFollowersOfNestedSharedSubtotals()
        Using stream As New MemoryStream()
            Dim bytes = CreateWorkbook()
            stream.Write(bytes, 0, bytes.Length)
            stream.Position = 0
            Using document = SpreadsheetDocument.Open(stream, True)
                Dim book = document.WorkbookPart
                Dim grid = DirectCast(book.GetPartById(book.Workbook.Sheets.Elements(Of Sheet)().First().Id.Value), WorksheetPart)
                Dim data = grid.Worksheet.GetFirstChild(Of SheetData)()
                data.GetFirstChild(Of Row)().Append(
                    New Cell With {.CellReference = "F1", .CellValue = New CellValue("10")},
                    New Cell With {.CellReference = "G1", .CellFormula = New CellFormula("SUBTOTAL(9,F1)") With {
                        .FormulaType = CellFormulaValues.Shared, .SharedIndex = 0UI, .Reference = "G1:G2"}})
                data.Append(New Row(
                    New Cell With {.CellReference = "F2", .CellValue = New CellValue("20")},
                    New Cell With {.CellReference = "G2", .CellFormula = New CellFormula With {
                        .FormulaType = CellFormulaValues.Shared, .SharedIndex = 0UI}}) With {.RowIndex = 2UI})
                data.Append(New Row(New Cell With {.CellReference = "G3", .CellValue = New CellValue("7")}) With {.RowIndex = 3UI})
            End Using
            Using workbook As New OpenXmlExcelDataOperations(stream.ToArray(), Options())
                workbook.WriteCellFormula(SheetName, 0, 1, "SUBTOTAL(9,G1:G3)", False)
                workbook.RecalculateAll()
                Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(7.0))
                Assert.That(ReadResult(workbook, "G2"), [Is].EqualTo(20.0))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ResolvesStructuredReferencesToHeadersWithEscapedLineBreaks()
        Dim selector = "Equipe[Annual" & vbLf & "'[kWh']]"
        Using stream As New MemoryStream()
            Dim bytes = CreateWorkbook(tableSheetName:="Data")
            stream.Write(bytes, 0, bytes.Length)
            stream.Position = 0
            Using document = SpreadsheetDocument.Open(stream, True)
                Dim book = document.WorkbookPart
                Dim listed = book.Workbook.Sheets.Elements(Of Sheet)().Single(Function(sheet) sheet.Name.Value = "Data")
                Dim data = DirectCast(book.GetPartById(listed.Id.Value), WorksheetPart)
                data.TableDefinitionParts.Single().Table.TableColumns.Elements(Of TableColumn)().Skip(1).First().Name = "Annual_x000a_[kWh]"
                book.Workbook.DefinedNames = New DefinedNames(New DefinedName(selector) With {.Name = "AnnualAmount"})
            End Using
            Using workbook As New OpenXmlExcelDataOperations(stream.ToArray(), Options())
                workbook.WriteCellFormula(SheetName, 0, 0, "SUM(AnnualAmount)", False)
                workbook.WriteCellFormula(SheetName, 0, 1, "SUM(" & selector & ")", False)
                workbook.RecalculateAll()
                Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(30.0))
                Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(30.0))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub RateConvergesFromTheDefaultGuessForALongLoan()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, "RATE(360,-1000,175000)", False)
            workbook.WriteCellFormula(SheetName, 0, 1, "ROUND(A1*12,4)", False)
            workbook.WriteCellFormula(SheetName, 0, 2, "RATE(360,-1000,175000,0,0,0.1)", False)
            workbook.WriteCellFormula(SheetName, 0, 3, "RATE(360,-1000,175000,0,0,10)", False)
            workbook.WriteCellFormula(SheetName, 0, 4, "RATE(360,-1000,175000,0,0,-0.9)", False)

            workbook.RecalculateAll()

            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(0.004631603526952479).Within(0.000000000001))
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(0.0556).Within(0.00000000000000001))
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(ReadResult(workbook, "A1")))
            Assert.That(ReadResult(workbook, "D1"), [Is].EqualTo("#NUM!"))
            Assert.That(ReadResult(workbook, "E1"), [Is].EqualTo("#NUM!"))
        End Using
    End Sub

    ' Excel applies transition evaluation to the sheet that owns the formula.
    <Test>
    Public Sub AppliesLotusTransitionEvaluationPerWorksheet()
        Const legacy As String = "Input's data"
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(transitionEvaluation:=True), Options(),
                                                          formulaEvaluationCulture:=CultureInfo.InvariantCulture)
            Dim cases As (Formula As String, Standard As Object, Transition As Object)() = {
                ("SUM(A1:B1)-B1", "#VALUE!", 100.0),
                ("A1-B2", 88.0, 100.0),
                ("ROUND(B2,1)", 12.0, 0.0),
                ("VALUE(B2)", 12.0, 12.0),
                ("B1=FALSE", False, True),
                ("B1=""n/a""", True, True),
                ("B1=""other""", False, False),
                ("B1&""!""", "n/a!", "n/a!"),
                ("IF(B1,1,2)", "#VALUE!", 2.0),
                ("2/B1", "#VALUE!", "#DIV/0!"),
                ("A1-NA()", "#N/A", "#N/A"),
                ("SUM(""12"",5)", 17.0, 5.0)
            }
            For Each sheet In {SheetName, legacy}
                workbook.WriteCellValue(sheet, 0, 0, 100)
                workbook.WriteCellValue(sheet, 0, 1, "n/a")
                workbook.WriteCellValue(sheet, 1, 1, "12")
                For index = 0 To cases.Length - 1
                    workbook.WriteCellFormula(sheet, index, 2, cases(index).Formula, False)
                Next
            Next
            workbook.WriteCellFormula(SheetName, 0, 3, "IFERROR('Input''s data'!C1-B1,123)", False)
            workbook.WriteCellFormula(legacy, 0, 3, "A1-Grid!B1", False)

            workbook.RecalculateAll()

            For index = 0 To cases.Length - 1
                Dim address = "C" & (index + 1).ToString(CultureInfo.InvariantCulture)
                Assert.That(ReadResult(workbook, address), [Is].EqualTo(cases(index).Standard), address)
                Assert.That(workbook.LookupCellValueAsObject(New ExcelCell(legacy, address, ExcelCell.ValueTypes.All),
                    FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(cases(index).Transition), address)
            Next
            Assert.That(ReadResult(workbook, "D1"), [Is].EqualTo(123.0))
            Assert.That(workbook.LookupCellValueAsObject(New ExcelCell(legacy, "D1", ExcelCell.ValueTypes.All),
                FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(100.0))
        End Using
    End Sub

    ' Reference results from Excel's legacy Formula property intersect with the formula cell.
    <Test>
    Public Sub IntersectsAnOrdinaryReferenceResultAtTheFormulaCell()
        Const source As String = "Input's data"
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            For row = 0 To 3
                For column = 0 To 2
                    workbook.WriteCellValue(source, row, column, (row + 1) * 100 + column + 1)
                Next
            Next
            workbook.MergeCells(SheetName, 7, 1, 7, 3)
            Dim cases As (Address As String, Formula As String, Expected As Object)() = {
                ("B1", "'Input''s data'!A1:C1", 102.0),
                ("B2", "@'Input''s data'!A2:C2", 202.0),
                ("D3", "'Input''s data'!A3:C3", "#VALUE!"),
                ("B4", "'Input''s data'!A3:C4", 402.0),
                ("B5", "@'Input''s data'!A3:C4", "#VALUE!"),
                ("G1", "'Input''s data'!A1:A4", 101.0),
                ("G2", "SUM('Input''s data'!A1:C1)", 306.0),
                ("B8", "'Input''s data'!A1:C1", 102.0)
            }
            For Each item In cases
                Dim cell As New ExcelCell(SheetName, item.Address, ExcelCell.ValueTypes.All)
                workbook.WriteCellFormula(SheetName, cell.RowIndex, cell.ColumnIndex, item.Formula, False)
            Next
            workbook.RecalculateAll()
            For Each item In cases
                Assert.That(ReadResult(workbook, item.Address), [Is].EqualTo(item.Expected), item.Address)
            Next
        End Using
    End Sub

    <Test>
    Public Sub ResolvesStructuredExcelTableReferencesToWorksheetRanges()
        Const input As String = "Données"
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(tableSheetName:=input), Options())
            Dim cases As (Address As String, Formula As String, Expected As Object)() = {
                ("A1", "SUM(Equipe[Amount])", 30.0),
                ("A2", "SUM(Equipe[[Amount]:[Tax]])", 33.0),
                ("A3", "SUM(Equipe[Rate'#])", 14.0),
                ("A4", "ROWS(Equipe[])", 2.0),
                ("A5", "COLUMNS(Equipe)", 5.0),
                ("A6", "INDEX(Equipe[#Headers],1,2)", "Amount"),
                ("A7", "INDEX(Equipe[#Totals],1,2)", "#REF!"),
                ("A8", "SUM(Equipe[#All])", 97.0),
                ("A9", "SUM(Equipe[[#Headers], [#Data], [Amount]])", 30.0),
                ("A10", "SUM(Equipe[Résumé])", 50.0),
                ("A11", "Données!B3", 20.0),
                ("B2", "Equipe[[#This Row],[Amount]]", 10.0),
                ("B3", "Equipe[@[Amount]:[Tax]]", 20.0),
                ("B4", "Equipe[@Amount]", "#VALUE!"),
                ("C3", "VLOOKUP(""B"",Equipe[],MATCH(""Tax"",Equipe[#Headers],0),FALSE)", 2.0)
            }
            For Each item In cases
                Dim cell As New ExcelCell(SheetName, item.Address, ExcelCell.ValueTypes.All)
                workbook.WriteCellFormula(SheetName, cell.RowIndex, cell.ColumnIndex, item.Formula, False)
            Next
            workbook.WriteCellFormula(input, 1, 4, "SUM([Amount])", False)
            workbook.WriteCellFormula(input, 2, 4, "[@Amount]", False)
            workbook.RecalculateAll()
            For Each item In cases
                Assert.That(ReadResult(workbook, item.Address), [Is].EqualTo(item.Expected), item.Address)
            Next
            Assert.That(workbook.LookupCellValueAsObject(input, 1, 4, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(30.0))
            Assert.That(workbook.LookupCellValueAsObject(input, 2, 4, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(20.0))
        End Using
    End Sub

    <Test>
    Public Sub IndirectResolvesLocalTableColumnsFromText()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(tableSheetName:="Data"), Options())
            workbook.WriteCellValue(SheetName, 0, 1, "Equipe[Amount]")
            Dim cases As (Formula As String, Expected As Object)() = {
                ("SUM(INDIRECT(B1))", 30.0),
                ("COUNTIF(INDIRECT(B1),"">=15"")", 1.0),
                ("SUM(INDIRECT(""Equipe[Amount]"",FALSE))", 30.0),
                ("SUM(INDIRECT(""Equipe[[Amount]:[Tax]]""))", 33.0),
                ("SUM(INDIRECT(""Equipe[]""))", 47.0),
                ("SUM(INDIRECT("" Equipe[Amount] ""))", "#REF!"),
                ("SUM(INDIRECT(""Equipe[Amount]+1""))", "#REF!"),
                ("SUM(INDIRECT(""Equipe[missing]""))", "#REF!"),
                ("SUM(INDIRECT(""Equipe[#Headers]""))", "#REF!")
            }
            For index = 0 To cases.Length - 1
                workbook.WriteCellFormula(SheetName, index, 2, cases(index).Formula, False)
            Next
            workbook.RecalculateAll()
            For index = 0 To cases.Length - 1
                Assert.That(ReadResult(workbook, ExcelCell.LocalCellAddress(index, 2)),
                            [Is].EqualTo(cases(index).Expected), cases(index).Formula)
            Next
        End Using
    End Sub

    <Test>
    Public Sub StructuredReferencesUseAnOpenLinkedTableAndItsTotals()
        Const sourceName As String = "table-source.xlsx"
        Dim session As New ExcelFormulaSession()
        Dim sourceOptions = Options()
        sourceOptions.FormulaSession = session
        sourceOptions.FormulaWorkbookName = sourceName
        Dim targetOptions = Options()
        targetOptions.FormulaSession = session
        targetOptions.FormulaWorkbookName = "table-target.xlsx"

        Using target As New OpenXmlExcelDataOperations(CreateWorkbook(linkedTableSource:=sourceName), targetOptions)
            target.WriteCellFormula(SheetName, 0, 0, "SUM([1]!Equipe[Amount])", False)
            target.WriteCellFormula(SheetName, 0, 1, "INDEX([1]!Equipe[#Totals],1,2)", False)
            target.WriteCellFormula(SheetName, 0, 2, "SUM([1]!Equipe[[#Data],[#Totals],[Amount]])", False)

            Assert.That(Assert.Throws(Of FormulaComplexityNotSupportedException)(AddressOf target.RecalculateAll).Message,
                        Does.Contain("External workbook [1] is unavailable"))
            Using source As New OpenXmlExcelDataOperations(CreateWorkbook(tableSheetName:="Data", includeTableTotals:=True), sourceOptions)
                target.RecalculateAll()
                Assert.That(ReadResult(target, "A1"), [Is].EqualTo(30.0))
                Assert.That(ReadResult(target, "B1"), [Is].EqualTo(30.0))
                Assert.That(ReadResult(target, "C1"), [Is].EqualTo(60.0))
            End Using
        End Using
    End Sub

    ' Excel's ordinary Formula intersects scalar operands. SUMPRODUCT enables array evaluation for its arguments.
    <Test>
    Public Sub IntersectsScalarOperandsAndLiftsScalarFunctionsInSumProduct()
        Const input As String = "Input's data"
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellValue(input, 0, 0, 5)
            workbook.WriteCellValue(input, 1, 0, -6)
            workbook.WriteCellValue(input, 2, 0, "text")
            workbook.WriteCellValue(input, 0, 1, 2)
            workbook.WriteCellValue(input, 1, 1, 3)
            workbook.WriteCellValue(input, 2, 1, 4)
            Dim cases As (Address As String, Formula As String, Expected As Object)() = {
                ("D2", "ISNUMBER('Input''s data'!A1:A3)", True),
                ("D3", "ISNUMBER('Input''s data'!A1:A3)", False),
                ("E2", "OR('Input''s data'!A1:A2>0)", False),
                ("E3", "OR('Input''s data'!A1:A2>0)", "#VALUE!"),
                ("F2", "IFERROR('Input''s data'!A1:A2,0)", -6.0),
                ("G2", "ABS('Input''s data'!A1:A2)", 6.0),
                ("H2", "--'Input''s data'!A1:A2+1", -5.0),
                ("I2", "SUMPRODUCT(--ISNUMBER('Input''s data'!A1:A3),'Input''s data'!B1:B3)", 5.0),
                ("J2", "SUMPRODUCT(--(ABS('Input''s data'!A1:A2)=6))", 1.0),
                ("K2", "SUMPRODUCT(ABS('Input''s data'!A1:A2))", 11.0),
                ("L2", "CONCATENATE('Input''s data'!A1:B1)", "#VALUE!")
            }
            For Each item In cases
                Dim cell As New ExcelCell(SheetName, item.Address, ExcelCell.ValueTypes.All)
                workbook.WriteCellFormula(SheetName, cell.RowIndex, cell.ColumnIndex, item.Formula, False)
            Next

            workbook.RecalculateAll()

            For Each item In cases
                Assert.That(ReadResult(workbook, item.Address), [Is].EqualTo(item.Expected), item.Address)
            Next
        End Using
    End Sub

    ' Microsoft Excel uses worksheet approximations for integer-order Bessel functions.
    <TestCase("BESSELJ(0,0)", 1.00000000283141)>
    <TestCase("BESSELJ(0,1)", 0.0)>
    <TestCase("BESSELJ(0.001,0)", 0.9999997528314128)>
    <TestCase("BESSELJ(-2.5,3)", -0.21660040280734166)>
    <TestCase("BESSELJ(1.9,2.9)", 0.3299258286697852)>
    <TestCase("BESSELJ(8,1)", 0.2346283865070744)>
    <TestCase("BESSELJ(8,2)", -0.11299371069092495)>
    <TestCase("BESSELJ(9,0)", -0.09033361104236715)>
    <TestCase("BESSELJ(0.5,4)", 0.0001607364763642876)>
    <TestCase("BESSELY(0.25,0)", -0.9315730314941617)>
    <TestCase("BESSELY(2.5,1)", 0.14591813750831284)>
    <TestCase("BESSELY(8,0)", 0.22352148924968093)>
    <TestCase("BESSELY(12,5)", -0.22981794649630774)>
    Public Sub MatchesExcelsOrdinaryBesselApproximations(formula As String, expected As Double)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(),
                                                          formulaEvaluationCulture:=CultureInfo.InvariantCulture)
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.WriteCellFormula(SheetName, 0, 1, "BESSELY(0,2)", False)
            workbook.WriteCellFormula(SheetName, 0, 2, "BESSELJ(1,-0.5)", False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected).Within(0.000000000000002))
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo("#NUM!"))
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo("#NUM!"))
        End Using
    End Sub

    <Test>
    Public Sub CriteriaMatchDateSerialsAndDateTextLikeExcel()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(),
                                                          formulaEvaluationCulture:=CultureInfo.GetCultureInfo("de-DE"))
            workbook.WriteCellFormula(SheetName, 0, 0, "DATE(2024,1,2)", False)
            workbook.WriteCellValue(SheetName, 1, 0, "2024-01-02")
            workbook.WriteCellFormula(SheetName, 2, 0, "DATE(2024,1,3)", False)
            workbook.WriteCellValue(SheetName, 3, 0, "2024-01-03")
            workbook.WriteCellValue(SheetName, 4, 0, "blue")
            workbook.WriteCellValue(SheetName, 5, 0, 2)
            Dim amounts = {13, 100, 17, 200}
            For index = 0 To amounts.Length - 1
                workbook.WriteCellValue(SheetName, index, 1, amounts(index))
            Next
            Dim cases As (Formula As String, Expected As Double)() = {
                ("COUNTIF(A1:A6,""2024-01-02"")", 2.0),
                ("COUNTIF(A1:A6,""<>2024-01-02"")", 5.0),
                ("COUNTIF(A1:A6,"">2024-01-02"")", 1.0),
                ("COUNTIF(A1:A6,""<2024-01-03"")", 2.0),
                ("COUNTIF(A1:A6,""2024-01-*"")", 2.0),
                ("COUNTIF(A1:A6,"">=02.01.2024"")", 2.0),
                ("COUNTIFS(A1:A4,"">=""&A2,A1:A4,""<=""&A4)", 2.0),
                ("AVERAGEIFS(B1:B4,A1:A4,"">=""&A2,A1:A4,""<=""&A4)", 15.0),
                ("COUNTIF(A1:A6,A1)", 2.0)
            }
            For index = 0 To cases.Length - 1
                workbook.WriteCellFormula(SheetName, index, 3, cases(index).Formula, False)
            Next
            workbook.RecalculateAll()
            For index = 0 To cases.Length - 1
                Assert.That(ReadResult(workbook, ExcelCell.LocalCellAddress(index, 3)),
                            [Is].EqualTo(cases(index).Expected), cases(index).Formula)
            Next
        End Using
    End Sub

    <TestCase("DATEVALUE(""1-JAN2026"")", 46023.0)>
    <TestCase("DATEVALUE(""1JAN2026"")", 46023.0)>
    <TestCase("DATEVALUE(""APRIL0"")", 36617.0)>
    <TestCase("DATEVALUE(""Jan1"")", 36892.0)>
    <TestCase("DATEVALUE(""Jan 1"")", 36892.0)>
    <TestCase("DATEVALUE(""Jan-1"")", 36892.0)>
    <TestCase("MONTH(""März0"")", 3.0)>
    <TestCase("MONTH(""April0"")", 4.0)>
    <TestCase("DATEVALUE(""1-MAY2026"")", "#VALUE!")>
    <TestCase("MONTH(""May0"")", "#VALUE!")>
    <TestCase("DATEVALUE(""JAN20260"")", "#VALUE!")>
    Public Sub ReadsJoinedMonthAndYearUsingTheGermanEvaluationCulture(formula As String, expected As Object)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(), formulaEvaluationCulture:=CultureInfo.GetCultureInfo("de-DE"))
            workbook.WriteCellFormula(SheetName, 0, 0, formula, False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
        End Using
    End Sub

    <Test>
    Public Sub DateAndTimeComponentsReadDateTextInScalarArguments()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options(),
                                                          formulaEvaluationCulture:=CultureInfo.GetCultureInfo("de-DE"))
            workbook.WriteCellValue(SheetName, 0, 0, "2024-01-02")
            workbook.WriteCellValue(SheetName, 1, 0, "18:30:45")
            Dim cases As (Formula As String, Expected As Object)() = {
                ("YEAR(A1)", 2024.0),
                ("MONTH(A1)", 1.0),
                ("DAY(A1)", 2.0),
                ("MONTH(""02.01.2024"")", 1.0),
                ("DAY(""2024-01-02 "")", 2.0),
                ("DAY("" 2024-01-02"")", "#VALUE!"),
                ("HOUR(A2)", 18.0),
                ("MINUTE(A2)", 30.0),
                ("SECOND(A2)", 45.0),
                ("HOUR("" 18:30:45"")", "#VALUE!"),
                ("MONTH(""2024-02-30"")", "#VALUE!")
            }
            For index = 0 To cases.Length - 1
                workbook.WriteCellFormula(SheetName, index, 3, cases(index).Formula, False)
            Next
            workbook.RecalculateAll()
            For index = 0 To cases.Length - 1
                Assert.That(ReadResult(workbook, ExcelCell.LocalCellAddress(index, 3)),
                            [Is].EqualTo(cases(index).Expected), cases(index).Formula)
            Next
        End Using
    End Sub

    ' Compare the exact result with the reference Excel build, including whether the operation is at the outermost level.
    <TestCase("(1+7*2^-52)-1", 0.0)>
    <TestCase("(1+8*2^-52)-1", 1.7763568394002505E-15)>
    <TestCase("((1+7*2^-52)-1)*1", 1.5543122344752192E-15)>
    <TestCase("SUM(1+7*2^-52,-1)", 0.0)>
    <TestCase("SUM(1+7*2^-52,-1,0)", 1.5543122344752192E-15)>
    <TestCase("IF(TRUE,(1+7*2^-52)-1,4)", 1.5543122344752192E-15)>
    <TestCase("1E-15+0", 1.0E-15)>
    Public Sub MatchesExcelsScopeOfNearZeroCancellation(formula As String, expected As Double)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, "B1", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula(SheetName, 0, 1, formula, immediatelyCalculateCellValue:=False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(expected))
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(expected))
        End Using
    End Sub

    ' The synthetic integer operands are exactly representable. Choose cases on either side of the intermediate rounding boundary.
    <TestCase(113714151, 19960517, 70719363, 12107950, 1.6079634513580399)>
    <TestCase(107697860, 56665146, 114395442, 16416592, 0.941452375472027)>
    <TestCase(96449912, 30928572, 89382308, 49300800, 1.0790716174854578)>
    Public Sub MatchesExcelsIntermediateDivisionRounding(aHigh As Integer, aLow As Integer,
                                                         bHigh As Integer, bLow As Integer, expected As Double)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellValue(SheetName, 0, 0, 67108864.0 * aHigh + aLow)
            workbook.WriteCellValue(SheetName, 0, 1, 67108864.0 * bHigh + bLow)
            workbook.WriteCellFormula(SheetName, 0, 2, "A1/B1", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula(SheetName, 0, 3, "IF(TRUE,A1/B1,0)", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula(SheetName, 0, 4, "-A1/B1", immediatelyCalculateCellValue:=False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(expected))
            Assert.That(ReadResult(workbook, "D1"), [Is].EqualTo(expected))
            Assert.That(ReadResult(workbook, "E1"), [Is].EqualTo(-expected))
        End Using
    End Sub

    <Test>
    Public Sub CalculatesPrecedentsAndAggregatesAcrossWorksheets()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, "SUM('Input''s data'!$A$1:A3)", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula(SheetName, 0, 1, "AVERAGE('Input''s data'!A1:A3)", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula(SheetName, 0, 2, "MIN('Input''s data'!A1:A3)+MAX('Input''s data'!A1:A3)+COUNT('Input''s data'!A1:A3)", immediatelyCalculateCellValue:=False)

            workbook.RecalculateSheet("grid")
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(12.0))
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(6.0))
            Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(14.0))

            workbook.WriteCellValue("Input's data", 0, 0, 8)
            Assert.That(ReadResult(workbook, "A1", FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(12.0))
            workbook.RecalculateCell(SheetName, 0, 0)
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(24.0))
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(6.0))
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(12.0))
        End Using
    End Sub

    <Test>
    Public Sub ReusedCriteriaRangesKeepEachFormulasDependenciesAfterAnEdit()
        Dim options = OpenXmlFormulaCalculationTest.Options()
        options.CalculateOnCellEdit = True
        options.DisableAutoCalculationInWorkbook = False
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), options)
            For index = 0 To 39
                workbook.WriteCellValue(SheetName, index, 0, index Mod 2)
                workbook.WriteCellValue(SheetName, index, 1, 2)
                workbook.WriteCellValue(SheetName, index, 2, 3)
            Next
            workbook.WriteCellFormula(SheetName, 0, 3, "SUMIF(A1:A40,1,B1:B40)", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula(SheetName, 0, 4, "SUMIF(A1:A40,1,C1:C40)", immediatelyCalculateCellValue:=False)
            workbook.RecalculateAll()
            Assert.That(ReadResult(workbook, "D1"), [Is].EqualTo(40.0))
            Assert.That(ReadResult(workbook, "E1"), [Is].EqualTo(60.0))

            workbook.WriteCellValue(SheetName, 0, 0, 1)
            Assert.That(ReadResult(workbook, "D1"), [Is].EqualTo(42.0))
            Assert.That(ReadResult(workbook, "E1"), [Is].EqualTo(63.0))
        End Using
    End Sub

    <Test>
    Public Sub KeepsExistingCachesAndImmediateEditsWhenCalculationIsUnsupported()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 0, "1+2", immediatelyCalculateCellValue:=True)
            workbook.WriteCellFormula(SheetName, 0, 1, "A1+4", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula(SheetName, 0, 2, "UNREGISTERED(A1, A1:B1)", immediatelyCalculateCellValue:=False)
            Dim unsupported = Assert.Throws(Of FormulaComplexityNotSupportedException)(Sub() workbook.RecalculateAll())
            Assert.That(unsupported.Cell.Address, [Is].EqualTo("C1"))
            Assert.That(unsupported.Formula, [Is].EqualTo("UNREGISTERED(A1, A1:B1)"))
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(3.0))
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, 1), [Is].True)
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, 2), [Is].True)

            Dim circular = Assert.Throws(Of CircularReferenceException)(
                Sub() workbook.WriteCellFormula(SheetName, 0, 0, "B1", immediatelyCalculateCellValue:=True))
            Assert.That(circular.Cell.Address, [Is].EqualTo("A1"))
            Assert.That(circular.Formula, [Is].EqualTo("B1"))
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(3.0))
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, 1), [Is].True)

            workbook.WriteCellFormula(SheetName, 0, 2, "'[external.xlsx]Data'!A1", immediatelyCalculateCellValue:=False)
            Assert.Throws(Of FormulaComplexityNotSupportedException)(Sub() ReadResult(workbook, "C1", FormulaCalculationMode.CalculateIfMissing))
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, 2), [Is].True)
        End Using
    End Sub

    ' Excel can answer these questions from the reference without calculating its cells.
    <TestCase("ROW(B3)", 3.0)>
    <TestCase("COLUMN($B$3)", 2.0)>
    <TestCase("ROW()", 3.0)>
    <TestCase("COLUMN()", 2.0)>
    <TestCase("ROW(B5:B2)", 2.0)>
    <TestCase("COLUMN(A3:C3)", 1.0)>
    <TestCase("ROWS(B2:B5)", 4.0)>
    <TestCase("COLUMNS(A3:C3)", 3.0)>
    <TestCase("ROW(IF(TRUE,B3,A1))", 3.0)>
    <TestCase("ROW('Input''s data'!A2)", 2.0)>
    <TestCase("COLUMNS(""text"")", 1.0)>
    <TestCase("ROWS(#REF!)", "#REF!")>
    Public Sub AddressFunctionsUseTheReferenceWithoutReadingItsValue(formula As String, expected As Object)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 2, 1, formula, immediatelyCalculateCellValue:=False)
            Assert.That(ReadResult(workbook, "B3", FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(expected))
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, 0), [Is].True)
            Assert.That(workbook.HasMissingCachedFormulaResult("Input's data", 1, 0), [Is].True)
        End Using
    End Sub

    <TestCase("SUM('Input''s data'!A1:'Input''s data'!A2)", 12.0)>
    <TestCase("SUM(A1:A1:A2)", 8.0)>
    <TestCase("SUM(A1:INDEX(A1:A3,2))", 8.0)>
    <TestCase("SUM(A1:OFFSET(A1,2,0))", 15.0)>
    <TestCase("SUM(A1:'Input''s data'!A2)", "#VALUE!")>
    Public Sub RangeOperatorAcceptsQualifiedAndCalculatedEndpoints(formula As String, expected As Object)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 1, 0, "5", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula(SheetName, 2, 0, "7", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula(SheetName, 0, 3, formula, immediatelyCalculateCellValue:=False)
            Assert.That(ReadResult(workbook, "D1", FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase("{1,2}", "D3", 1.0)>
    <TestCase("SUM({1,2})", "D3", 3.0)>
    <TestCase("IF(A1:B1>0.5,10,20)", "A3", 20.0)>
    <TestCase("IF(A1:B1>0.5,10,20)", "B3", 10.0)>
    <TestCase("IF(A1:B1>0.5,10,20)", "D3", "#VALUE!")>
    <TestCase("SUM(IF(A1:B1>0.5,10,20))", "B3", 10.0)>
    <TestCase("SUMPRODUCT(IF(A1:B1>0.5,10,20))", "D3", 30.0)>
    <TestCase("D2+ACOS(A1:B1)", "B3", 0.7227342478134157)>
    <TestCase("VLOOKUP(A1:B1,A1:B2,2,FALSE)", "B3", "#N/A")>
    <TestCase("VLOOKUP(A1:B1,A1:B2,2,FALSE)", "A3", 0.75)>
    Public Sub LegacyScalarArgumentsIntersectTheCallerAndArrayContextsKeepTheirShape(
        formula As String, address As String, expected As Object)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellValue(SheetName, 0, 0, 0.25)
            workbook.WriteCellValue(SheetName, 0, 1, 0.75)
            workbook.WriteCellValue(SheetName, 1, 0, 0.5)
            workbook.WriteCellValue(SheetName, 1, 1, 8.0)
            workbook.WriteCellValue(SheetName, 1, 3, 0.0)
            Dim target As New ExcelCell(SheetName, address, ExcelCell.ValueTypes.All)
            workbook.WriteCellFormula(SheetName, target.RowIndex, target.ColumnIndex, formula, immediatelyCalculateCellValue:=False)
            Dim actual = ReadResult(workbook, address, FormulaCalculationMode.CalculateIfMissing)
            If TypeOf expected Is Double Then
                Assert.That(actual, [Is].EqualTo(expected).Within(0.000000000000001))
            Else
                Assert.That(actual, [Is].EqualTo(expected))
            End If
        End Using
    End Sub

    <Test>
    Public Sub ExplicitCurrentWorkbookQualifierUsesTheWorkbookScopedName()
        Using stream As New MemoryStream()
            Dim bytes = CreateWorkbook()
            stream.Write(bytes, 0, bytes.Length)
            Using document = SpreadsheetDocument.Open(stream, True)
                document.WorkbookPart.Workbook.DefinedNames = New DefinedNames(
                    New DefinedName("6") With {.Name = "Metric"},
                    New DefinedName("10") With {.Name = "Metric", .LocalSheetId = 0UI})
            End Using
            Using workbook As New OpenXmlExcelDataOperations(stream.ToArray(), Options())
                workbook.WriteCellFormula(SheetName, 0, 1, "[0]!Metric+Metric", immediatelyCalculateCellValue:=False)
                Assert.That(ReadResult(workbook, "B1", FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(16.0))
            End Using
        End Using
    End Sub

    <TestCase("""0%""*5", 0.0)>
    <TestCase("""12,5%""*8", 1.0)>
    <TestCase(""" 25% ""*4", 1.0)>
    <TestCase("""25%%""*16", "#VALUE!")>
    <TestCase("""1.234,56""*2", 2469.12)>
    <TestCase("DOLLAR(1234.56)*2", 2469.12)>
    <TestCase("--""2.2025""", 22025.0)>
    <TestCase("ABS(""1.23456"")", 123456.0)>
    <TestCase("CEILING(""1.23456%"",1)", 1235.0)>
    <TestCase("VALUE(""1.23456E+1"")", 1234560.0)>
    <TestCase("--""1..2""", "#VALUE!")>
    <TestCase("--""1.234.56""", "#VALUE!")>
    <TestCase("""1,234.56""*2", "#VALUE!")>
    Public Sub ArithmeticCoercesLocalizedNumbersFromText(formula As String, expected As Object)
        Dim options = OpenXmlFormulaCalculationTest.Options()
        options.FormulaEvaluationCulture = CultureInfo.GetCultureInfo("de-DE")
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), options)
            workbook.WriteCellFormula(SheetName, 0, 3, formula, immediatelyCalculateCellValue:=False)
            Assert.That(ReadResult(workbook, "D1", FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(expected))
        End Using
    End Sub

    <TestCase(True, 2.99, 299.0, 0.0036, 1230.0)>
    <TestCase(False, 2.9892, 298.92, 0.0035833333333333, 1234.56789)>
    Public Sub DisplayedPrecisionChangesTheResultAndItsDependents(enabled As Boolean, number As Double, dependent As Double,
                                                                percentage As Double, scientific As Double)
        Using stream As New MemoryStream()
            Dim bytes = CreateWorkbook()
            stream.Write(bytes, 0, bytes.Length)
            Using document = SpreadsheetDocument.Open(stream, True)
                Dim part = document.WorkbookPart
                part.Workbook.CalculationProperties = New CalculationProperties With {.FullPrecision = Not enabled}
                Dim styles = part.AddNewPart(Of WorkbookStylesPart)()
                styles.Stylesheet = New Stylesheet(New CellFormats(
                    New CellFormat With {.NumberFormatId = 0UI},
                    New CellFormat With {.NumberFormatId = 2UI},
                    New CellFormat With {.NumberFormatId = 10UI},
                    New CellFormat With {.NumberFormatId = 11UI}))
                Dim grid = DirectCast(part.GetPartById(part.Workbook.Sheets.Elements(Of Sheet)().First().Id.Value), WorksheetPart)
                Dim row = grid.Worksheet.GetFirstChild(Of SheetData)().GetFirstChild(Of Row)()
                row.Append(
                    New Cell With {.CellReference = "B1", .StyleIndex = 1UI, .CellFormula = New CellFormula("2.9892")},
                    New Cell With {.CellReference = "C1", .CellFormula = New CellFormula("B1*100")},
                    New Cell With {.CellReference = "D1", .StyleIndex = 2UI, .CellFormula = New CellFormula("0.0035833333333333")},
                    New Cell With {.CellReference = "E1", .StyleIndex = 3UI, .CellFormula = New CellFormula("1234.56789")},
                    New Cell With {.CellReference = "F1", .StyleIndex = 2UI, .CellFormula = New CellFormula("ROUND(0.004647,5)")},
                    New Cell With {.CellReference = "G1", .CellFormula = New CellFormula("F1*2")})
            End Using
            Using workbook As New OpenXmlExcelDataOperations(stream.ToArray(), Options())
                workbook.RecalculateAll()
                Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(number))
                Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo(dependent).Within(0.0000000000001))
                Assert.That(ReadResult(workbook, "D1"), [Is].EqualTo(percentage))
                Assert.That(ReadResult(workbook, "E1"), [Is].EqualTo(scientific))
                Assert.That(ReadResult(workbook, "F1"), [Is].EqualTo(If(enabled, 0.0047, 0.00465)).Within(0.0000000000001))
                Assert.That(ReadResult(workbook, "G1"), [Is].EqualTo(If(enabled, 0.0094, 0.0093)).Within(0.0000000000001))
            End Using
        End Using
    End Sub

    ' Nested formulas evaluate ROW and COLUMN using their own addresses.
    <Test>
    Public Sub AddressFunctionsUseThePrecedentsLocation()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula("Input's data", 1, 2, "ROW()+COLUMN()", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula(SheetName, 0, 0, "'Input''s data'!C2", immediatelyCalculateCellValue:=True)
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(5.0))
        End Using
    End Sub

    <TestCase("B3+1")>
    <TestCase("SUM(B2:B5)")>
    <TestCase("SUM(#DIV/0!,B3)")>
    <TestCase("IF(TRUE,B3,7)")>
    <TestCase("ROWS(B3+1)")>
    Public Sub ValueCyclesAlwaysRaiseTheCircularReferenceException(formula As String)
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 2, 1, formula, immediatelyCalculateCellValue:=False)
            Dim cycle = Assert.Throws(Of CircularReferenceException)(
                Sub() workbook.RecalculateCell(SheetName, 2, 1, throwExceptionOnCalculationError:=False))
            Assert.That(cycle.Cell.SheetName, [Is].EqualTo(SheetName))
            Assert.That(cycle.Cell.Address, [Is].EqualTo("B3"))
            Assert.That(cycle.Formula, [Is].EqualTo(formula))
            Assert.Throws(Of CircularReferenceException)(Sub() ReadResult(workbook, "B3", FormulaCalculationMode.CalculateIfMissing))
            Dim htmlOptions As New HtmlSheetExportOptions With {
                .FormulaCalculationMode = FormulaCalculationMode.CalculateIfMissing, .MissingFormulaResultText = ""
            }
            Assert.Throws(Of CircularReferenceException)(Sub() workbook.ExportSheetToHtml(SheetName, htmlOptions))
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 2, 1), [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub CrossWorksheetCycleLeavesStagedCachesUnchanged()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
            workbook.WriteCellFormula(SheetName, 0, 1, "'Input''s data'!A2", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula("Input's data", 1, 0, "Grid!B1+1", immediatelyCalculateCellValue:=False)
            Assert.Throws(Of CircularReferenceException)(Sub() workbook.RecalculateAll())
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, 0), [Is].True)
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, 1), [Is].True)
            Assert.That(workbook.HasMissingCachedFormulaResult("Input's data", 1, 0), [Is].True)
        End Using
    End Sub

    ' Each Excel FormulaArray call has a single destination even when the internal result is an array.
    <Test>
    Public Sub RecalculatesExcelLegacyArraysWithSingleCellOutput()
        Const source As String = "'Input''s data'!"
        Dim cases As (Formula As String, Expected As Object)() = {
            ("SUM(" & source & "A1:A2+1)", 1.0),
            (source & "A1:A2", 5.0),
            ("ABS(" & source & "A1:A2)", 5.0),
            ("OR(" & source & "A1:A2>0)", True),
            ("ISNUMBER(" & source & "B1:B2)", False),
            ("IF(" & source & "A1:A2>0,""Positive"",""Other"")", "Positive"),
            ("IFERROR(" & source & "A1:A2,0)", 5.0)
        }
        Dim bytes = CreateWorkbook()
        Using stream As New MemoryStream()
            stream.Write(bytes, 0, bytes.Length)
            Using file = SpreadsheetDocument.Open(stream, True)
                Dim sheet = file.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().First()
                Dim part = DirectCast(file.WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                Dim cells = cases.Select(Function(item, index)
                                             Dim address = ExcelCell.LocalCellAddress(4, index + 2)
                                             Return New Cell With {.CellReference = address,
                                                 .CellFormula = New CellFormula(item.Formula) With {
                                                     .FormulaType = CellFormulaValues.Array, .Reference = address
                                                 }}
                                         End Function)
                part.Worksheet = New Worksheet(New SheetData(New Row(cells) With {.RowIndex = 5UI}))
            End Using
            bytes = stream.ToArray()
        End Using
        Dim output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook As New OpenXmlExcelDataOperations(bytes, Options())
                workbook.WriteCellValue("Input's data", 0, 0, 5)
                workbook.WriteCellValue("Input's data", 1, 0, -6)
                workbook.WriteCellValue("Input's data", 0, 1, "word")
                workbook.WriteCellValue("Input's data", 1, 1, 12)
                workbook.RecalculateAll()
                workbook.SaveCopyAs(output, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using reopened As New OpenXmlExcelDataOperations(output, OpenMode.OpenExistingFile, Options())
                For index = 0 To cases.Length - 1
                    Dim address = ExcelCell.LocalCellAddress(4, index + 2)
                    Assert.That(ReadResult(reopened, address), [Is].EqualTo(cases(index).Expected), address)
                Next
            End Using
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().First()
                Dim part = DirectCast(file.WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                For Each cell In part.Worksheet.Descendants(Of Cell)()
                    Assert.That(cell.CellFormula.FormulaType.Value, [Is].EqualTo(CellFormulaValues.Array))
                    Assert.That(cell.CellFormula.Reference.Value, [Is].EqualTo(cell.CellReference.Value))
                Next
            End Using
        Finally
            If File.Exists(output) Then File.Delete(output)
        End Try
    End Sub

    ' A fixed array must insert new cells in worksheet order and keep neighboring implicit cell addresses.
    <Test>
    Public Sub WritesNewFixedArrayCellsBetweenAndAfterExistingCells()
        Dim original = CreateWorkbook()
        Using stream As New MemoryStream()
            stream.Write(original, 0, original.Length)
            Using file = SpreadsheetDocument.Open(stream, True)
                Dim sheet = file.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().First()
                Dim part = DirectCast(file.WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                part.Worksheet = New Worksheet(New SheetData(
                    New Row(
                        New Cell With {.CellReference = "A2", .CellValue = New CellValue(10)},
                        New Cell With {.CellReference = "B2", .CellFormula = New CellFormula("_xlfn.SEQUENCE(2,3)") With {
                            .FormulaType = CellFormulaValues.Array, .Reference = "B2:D3"}},
                        New Cell With {.CellReference = "D2"},
                        New Cell With {.CellReference = "E2", .CellValue = New CellValue(50)},
                        New Cell With {.CellValue = New CellValue(60)}) With {.RowIndex = 2UI},
                    New Row(New Cell With {.CellReference = "A3", .CellValue = New CellValue(70)}, New ExtensionList()) With {.RowIndex = 3UI}))
            End Using
            Using workbook As New OpenXmlExcelDataOperations(stream.ToArray(), Options())
                workbook.RecalculateAll()
                Assert.That(ReadResult(workbook, "C2"), [Is].EqualTo(2.0))
                Assert.That(ReadResult(workbook, "D2"), [Is].EqualTo(3.0))
                Assert.That(ReadResult(workbook, "B3"), [Is].EqualTo(4.0))
                Assert.That(ReadResult(workbook, "D3"), [Is].EqualTo(6.0))
                Assert.That(ReadResult(workbook, "E2"), [Is].EqualTo(50.0))
                Assert.That(ReadResult(workbook, "F2"), [Is].EqualTo(60.0))
                Assert.That(ReadResult(workbook, "A3"), [Is].EqualTo(70.0))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub RecalculatesAndClearsTheWholeFixedArrayRange()
        Dim original = CreateWorkbook()
        Dim bytes As Byte()
        Using stream As New MemoryStream()
            stream.Write(original, 0, original.Length)
            Using file = SpreadsheetDocument.Open(stream, True)
                Dim sheet = file.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().First()
                Dim part = DirectCast(file.WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                part.Worksheet = New Worksheet(New SheetData(
                    New Row(
                        New Cell With {.CellReference = "B1", .CellFormula = New CellFormula("SUM(D5:E6)")},
                        New Cell With {.CellReference = "C1", .CellFormula = New CellFormula("_xlfn.ANCHORARRAY(C5)")}) With {.RowIndex = 1UI},
                    New Row(
                        New Cell With {.CellReference = "C5",
                            .CellFormula = New CellFormula("ABS('Input''s data'!A1:A2)") With {
                                .FormulaType = CellFormulaValues.Array, .Reference = "C5:E7"}},
                        New Cell With {.CellReference = "G5",
                            .CellFormula = New CellFormula("'Input''s data'!A1:B2") With {
                                .FormulaType = CellFormulaValues.Array, .Reference = "G5:G6"}}) With {.RowIndex = 5UI}))
            End Using
            bytes = stream.ToArray()
        End Using
        Dim output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook As New OpenXmlExcelDataOperations(bytes, Options())
                workbook.WriteCellValue("Input's data", 0, 0, 5)
                workbook.WriteCellValue("Input's data", 1, 0, -6)
                workbook.WriteCellValue("Input's data", 0, 1, 7)
                workbook.WriteCellValue("Input's data", 1, 1, 8)
                Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 5, 4), [Is].True)
                Assert.That(ReadResult(workbook, "E6", FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(6.0))
                Assert.That(ReadResult(workbook, "C5"), [Is].EqualTo(5.0))
                Assert.That(ReadResult(workbook, "D5"), [Is].EqualTo(5.0))
                Assert.That(ReadResult(workbook, "E7"), [Is].EqualTo("#N/A"))
                Assert.That(ReadResult(workbook, "B1", FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(22.0))
                Assert.That(ReadResult(workbook, "C1", FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo("#REF!"))
                Assert.Throws(Of NotSupportedException)(Sub() workbook.WriteCellValue(SheetName, 5, 4, 9))

                workbook.ResetCellValueFromFormulaCell(SheetName, 4, 2)
                Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 5, 4), [Is].True)
                workbook.ResetCellValueFromFormulaCellInWholeWorkbook()
                Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 5, 6), [Is].True)
                workbook.WriteCellValue("Input's data", 1, 0, -9)
                workbook.RecalculateAll()
                workbook.SaveCopyAs(output, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using reopened As New OpenXmlExcelDataOperations(output, OpenMode.OpenExistingFile, Options())
                Assert.That(ReadResult(reopened, "E6"), [Is].EqualTo(9.0))
                Assert.That(ReadResult(reopened, "E7"), [Is].EqualTo("#N/A"))
                Assert.That(ReadResult(reopened, "G5"), [Is].EqualTo(5.0))
                Assert.That(ReadResult(reopened, "G6"), [Is].EqualTo(-9.0))
                Assert.That(ReadResult(reopened, "B1"), [Is].EqualTo(28.0))
            End Using
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().First()
                Dim part = DirectCast(file.WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                Dim anchors = part.Worksheet.Descendants(Of Cell)().Where(
                    Function(cell) If(cell.CellFormula?.FormulaType?.Value, CellFormulaValues.Normal) = CellFormulaValues.Array).ToArray()
                Assert.That(anchors.Select(Function(cell) cell.CellFormula.Reference.Value).ToArray(),
                            [Is].EqualTo({"C5:E7", "G5:G6"}))
                Assert.That(anchors.All(Function(cell) cell.CellMetaIndex Is Nothing), [Is].True)
            End Using
        Finally
            If File.Exists(output) Then File.Delete(output)
        End Try
    End Sub

    ' Expected values were recorded from Excel Range.Table in all three orientations.
    <TestCase(False)>
    <TestCase(True)>
    Public Sub RecalculatesDataTableScenariosWithoutChangingInputs(automaticExceptTables As Boolean)
        Dim options = OpenXmlFormulaCalculationTest.Options()
        options.CalculateOnCellEdit = True
        Dim bytes = CreateDataTableWorkbook(automaticExceptTables)
        Dim output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook As New OpenXmlExcelDataOperations(bytes, options)
                workbook.RecalculateAll()

                Dim expected As (Address As String, Value As Double)() = {
                    ("B3", 14.0), ("C3", 16.0), ("D3", 18.0),
                    ("B4", 4.0), ("C4", 8.0), ("D4", 12.0),
                    ("B9", 14.0), ("C9", 4.0), ("B10", 16.0), ("C10", 8.0), ("B11", 18.0), ("C11", 12.0),
                    ("B16", 14.0), ("C16", 18.0), ("B17", 17.0), ("C17", 21.0),
                    ("H1", 10.0), ("H2", 4.0), ("H3", 32.0), ("H4", 40.0), ("B19", 48.0)
                }
                For Each item In expected
                    Assert.That(ReadResult(workbook, item.Address), [Is].EqualTo(item.Value), item.Address)
                Next

                workbook.WriteCellValue(SheetName, 1, 7, 6)
                Assert.That(ReadResult(workbook, "H3"), [Is].EqualTo(38.0))
                Assert.That(ReadResult(workbook, "C3"), [Is].EqualTo(If(automaticExceptTables, 16.0, 22.0)))
                Assert.That(ReadResult(workbook, "B19"), [Is].EqualTo(If(automaticExceptTables, 48.0, 66.0)))

                workbook.ResetCellValueFromFormulaCell(SheetName, 2, 1)
                Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 2, 2), [Is].True)
                Assert.That(ReadResult(workbook, "C3", FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(22.0))
                Assert.That(ReadResult(workbook, "H1"), [Is].EqualTo(10.0))
                Assert.That(ReadResult(workbook, "H2"), [Is].EqualTo(6.0))
                Assert.That(ReadResult(workbook, "H3"), [Is].EqualTo(38.0))
                workbook.SaveCopyAs(output, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using

            Using reopened As New OpenXmlExcelDataOperations(output, OpenMode.OpenExistingFile, OpenXmlFormulaCalculationTest.Options())
                Assert.That(ReadResult(reopened, "C3"), [Is].EqualTo(22.0))
                Assert.That(ReadResult(reopened, "C17"), [Is].EqualTo(21.0))
            End Using
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().First()
                Dim part = DirectCast(file.WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                Dim groups = part.Worksheet.Descendants(Of CellFormula)().Where(
                    Function(formula) If(formula.FormulaType?.Value, CellFormulaValues.Normal) = CellFormulaValues.DataTable).ToArray()
                Assert.That(groups.Select(Function(formula) formula.Reference.Value).ToArray(),
                            [Is].EqualTo({"B3:D4", "B9:C11", "B16:C17"}))
                Assert.That(groups(2).R2.Value, [Is].EqualTo("H2"))
            End Using
        Finally
            If File.Exists(output) Then File.Delete(output)
        End Try
    End Sub

    <Test>
    Public Sub ClearsTheEntireDataTableAndRejectsPartialEdits()
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableCalculationEngine = False}
        Using workbook As New OpenXmlExcelDataOperations(CreateDataTableWorkbook(False), options)
            workbook.RecalculateAll()
            Assert.Throws(Of NotSupportedException)(Sub() workbook.ClearCells(New ExcelRange("Grid", "B3:C4")))
            Assert.Throws(Of NotSupportedException)(Sub() workbook.WriteCellValue("Grid", 2, 1, 7))
            Assert.Throws(Of NotSupportedException)(Sub() workbook.WriteCellFormula("Grid", 3, 3, "1+2", False))
            Assert.That(workbook.LookupCellValueAsObject("Grid", 2, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(14.0))

            workbook.ClearCells(New ExcelRange("Grid", "B3:D4"))
            Assert.That(workbook.LookupCellValueAsObject("Grid", 2, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].Null)
            Assert.That(workbook.LookupCellValueAsObject("Grid", 1, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(1.0))
            workbook.WriteCellFormula("Grid", 2, 1, "1+2", True)
            Assert.That(workbook.LookupCellValueAsObject("Grid", 2, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(3.0))
        End Using
    End Sub

    Private Shared Function CreateDataTableWorkbook(automaticExceptTables As Boolean) As Byte()
        Dim original = CreateWorkbook()
        Using stream As New MemoryStream()
            stream.Write(original, 0, original.Length)
            Using file = SpreadsheetDocument.Open(stream, True)
                Dim sheets = file.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().ToArray()
                Dim grid = DirectCast(file.WorkbookPart.GetPartById(sheets(0).Id.Value), WorksheetPart)
                Dim input = DirectCast(file.WorkbookPart.GetPartById(sheets(1).Id.Value), WorksheetPart)
                input.Worksheet = New Worksheet(New SheetData(
                    New Row(DataTableTestCell("B1", "Grid!H1*2")) With {.RowIndex = 1UI}))
                grid.Worksheet = New Worksheet(New SheetData(
                    New Row(DataTableTestCell("H1", 10)) With {.RowIndex = 1UI},
                    New Row(DataTableTestCell("B2", 1), DataTableTestCell("C2", 2), DataTableTestCell("D2", 3),
                            DataTableTestCell("H2", 4)) With {.RowIndex = 2UI},
                    New Row(DataTableTestCell("A3", "H3"), DataTableTestAnchor("B3", "B3:D4", True),
                            DataTableTestCell("H3", "'Input''s data'!B1+3*H2")) With {.RowIndex = 3UI},
                    New Row(DataTableTestCell("A4", "H4"), DataTableTestCell("H4", "H1*H2")) With {.RowIndex = 4UI},
                    New Row(DataTableTestCell("B8", "H3"), DataTableTestCell("C8", "H4")) With {.RowIndex = 8UI},
                    New Row(DataTableTestCell("A9", 1), DataTableTestAnchor("B9", "B9:C11", False)) With {.RowIndex = 9UI},
                    New Row(DataTableTestCell("A10", 2)) With {.RowIndex = 10UI},
                    New Row(DataTableTestCell("A11", 3)) With {.RowIndex = 11UI},
                    New Row(DataTableTestCell("A15", "H3"), DataTableTestCell("B15", 1),
                            DataTableTestCell("C15", 3)) With {.RowIndex = 15UI},
                    New Row(DataTableTestCell("A16", 4), DataTableTestAnchor("B16", "B16:C17", True, "H2")) With {.RowIndex = 16UI},
                    New Row(DataTableTestCell("A17", 5)) With {.RowIndex = 17UI},
                    New Row(DataTableTestCell("B19", "SUM(B3:D3)")) With {.RowIndex = 19UI}))
                If automaticExceptTables Then
                    file.WorkbookPart.Workbook.CalculationProperties = New CalculationProperties With {.CalculationMode = CalculateModeValues.AutoNoTable}
                End If
            End Using
            Return stream.ToArray()
        End Using
    End Function

    Private Shared Function DataTableTestCell(address As String, value As Integer) As Cell
        Return New Cell With {.CellReference = address, .CellValue = New CellValue(value.ToString(CultureInfo.InvariantCulture))}
    End Function

    Private Shared Function DataTableTestCell(address As String, formula As String) As Cell
        Return New Cell With {.CellReference = address, .CellFormula = New CellFormula(formula)}
    End Function

    Private Shared Function DataTableTestAnchor(address As String, output As String, rowInput As Boolean, Optional second As String = Nothing) As Cell
        Return New Cell With {.CellReference = address, .CellFormula = New CellFormula With {
            .FormulaType = CellFormulaValues.DataTable, .Reference = output, .DataTableRow = rowInput, .R1 = "H1",
            .DataTable2D = second IsNot Nothing, .R2 = second
        }}
    End Function

    <Test>
    Public Sub RejectsObstructedFixedArrayWithoutWritingCaches()
        Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(arrayFormula:=True), Options())
            Dim unsupported = Assert.Throws(Of FormulaComplexityNotSupportedException)(
                Sub() ReadResult(workbook, "A1", FormulaCalculationMode.CalculateIfMissing))
            Assert.That(unsupported.Formula, [Is].EqualTo("1+2"))
            Assert.That(unsupported.Message, Does.Contain("array"))
            Assert.Throws(Of FormulaComplexityNotSupportedException)(Sub() workbook.RecalculateCell(SheetName, 1, 0))
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, 0), [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub RequiresOptInAndCanCalculateOnOpenWhenRequested()
        Dim bytes = CreateWorkbook()
        Using workbook As New OpenXmlExcelDataOperations(bytes, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Assert.Throws(Of FeatureDisabledException)(Sub() ReadResult(workbook, "A1", FormulaCalculationMode.CalculateIfMissing))
        End Using
        Using workbook As New OpenXmlExcelDataOperations(bytes, Options())
            Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, 0), [Is].True)
        End Using
        Using workbook As New OpenXmlExcelDataOperations(bytes, Options(calculateOnOpen:=True))
            Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(3.0))
        End Using
    End Sub

    <Test>
    Public Sub SavesTypedCachesAndFormulaTextForCacheOnlyReaders()
        Dim destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook As New OpenXmlExcelDataOperations(CreateWorkbook(), Options())
                workbook.WriteCellFormula(SheetName, 0, 1, "1=2", immediatelyCalculateCellValue:=True)
                workbook.WriteCellFormula(SheetName, 0, 2, """_x0041_""", immediatelyCalculateCellValue:=True)
                workbook.WriteCellFormula(SheetName, 0, 3, """""", immediatelyCalculateCellValue:=True)
                workbook.WriteCellFormula(SheetName, 0, 4, "1/0", immediatelyCalculateCellValue:=False)
                Assert.Throws(Of InvalidOperationException)(Sub() workbook.RecalculateCell(SheetName, 0, 4))
                Assert.That(ReadResult(workbook, "E1"), [Is].EqualTo("#DIV/0!"))
                workbook.RecalculateAll()
                workbook.SaveCopyAs(destination, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using workbook As New OpenXmlExcelDataOperations(File.ReadAllBytes(destination), New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
                Assert.That(ReadResult(workbook, "A1"), [Is].EqualTo(3.0))
                Assert.That(ReadResult(workbook, "B1"), [Is].EqualTo(False))
                Assert.That(ReadResult(workbook, "C1"), [Is].EqualTo("_x0041_"))
                Assert.That(ReadResult(workbook, "D1"), [Is].EqualTo(""))
                Assert.That(ReadResult(workbook, "E1"), [Is].EqualTo("#DIV/0!"))
                For column = 0 To 4
                    Assert.That(workbook.HasMissingCachedFormulaResult(SheetName, 0, column), [Is].False)
                Next
            End Using
            Using file = SpreadsheetDocument.Open(destination, False)
                Dim part = file.WorkbookPart
                Dim sheet = part.Workbook.Sheets.Elements(Of Sheet)().First()
                Dim first = DirectCast(part.GetPartById(sheet.Id.Value), WorksheetPart).Worksheet.Descendants(Of Cell)().First()
                Assert.That(first.CellFormula.Text, [Is].EqualTo("1+2"))
                Assert.That(first.CellValue.Text, [Is].EqualTo("3"))
            End Using
        Finally
            If File.Exists(destination) Then File.Delete(destination)
        End Try
    End Sub

    Private Shared Function ReadResult(workbook As OpenXmlExcelDataOperations, address As String,
                                       Optional mode As FormulaCalculationMode = FormulaCalculationMode.UseCachedValueOnly) As Object
        Return workbook.LookupCellValueAsObject(New ExcelCell(SheetName, address, ExcelCell.ValueTypes.All), mode)
    End Function

    Private Shared Function CreateWorkbook(Optional arrayFormula As Boolean = False,
                                           Optional transitionEvaluation As Boolean = False,
                                           Optional tableSheetName As String = Nothing,
                                           Optional includeTableTotals As Boolean = False,
                                           Optional linkedTableSource As String = Nothing) As Byte()
        Using stream As New MemoryStream()
            Using file = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook)
                Dim part = file.AddWorkbookPart()
                Dim grid = part.AddNewPart(Of WorksheetPart)()
                Dim input = part.AddNewPart(Of WorksheetPart)()
                part.Workbook = New Workbook(New Sheets(
                    New Sheet With {.Name = SheetName, .SheetId = 1UI, .Id = part.GetIdOfPart(grid)},
                    New Sheet With {.Name = If(tableSheetName, "Input's data"), .SheetId = 2UI, .Id = part.GetIdOfPart(input)}))
                Dim formula As New CellFormula("1+2")
                If arrayFormula Then
                    formula.FormulaType = CellFormulaValues.Array
                    formula.Reference = "A1:A2"
                End If
                grid.Worksheet = New Worksheet(New SheetData(
                    New Row(New Cell With {.CellReference = "A1", .CellFormula = formula}) With {.RowIndex = 1UI}))
                If arrayFormula Then
                    grid.Worksheet.GetFirstChild(Of SheetData)().Append(New Row(New Cell With {.CellReference = "A2",
                        .CellFormula = New CellFormula("8")}) With {.RowIndex = 2UI})
                End If
                input.Worksheet = New Worksheet(New SheetData(
                    New Row(New Cell With {.CellReference = "A1", .CellValue = New CellValue("4")}) With {.RowIndex = 1UI},
                    New Row(New Cell With {.CellReference = "A2", .CellFormula = New CellFormula("A1*2")}) With {.RowIndex = 2UI},
                    New Row(New Cell With {.CellReference = "A3", .DataType = CellValues.Boolean, .CellValue = New CellValue("1")}) With {.RowIndex = 3UI}))
                If transitionEvaluation Then input.Worksheet.SheetProperties = New SheetProperties With {.TransitionEvaluation = True}
                If tableSheetName IsNot Nothing Then PopulateFormulaTable(input, includeTableTotals)
                If linkedTableSource IsNot Nothing Then
                    Dim link = part.AddNewPart(Of ExternalWorkbookPart)()
                    Dim relationship = link.AddExternalRelationship(
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath",
                        New Uri(linkedTableSource, UriKind.Relative))
                    link.ExternalLink = New ExternalLink(New ExternalBook(New SheetNames(New SheetName With {.Val = "Data"})) With {.Id = relationship.Id})
                    part.Workbook.ExternalReferences = New ExternalReferences(New ExternalReference With {.Id = part.GetIdOfPart(link)})
                End If
            End Using
            Return stream.ToArray()
        End Using
    End Function

    Private Shared Sub PopulateFormulaTable(sheet As WorksheetPart, includeTotals As Boolean)
        Dim names = {"Item", "Amount", "Tax", "Rate#", "Résumé"}
        Dim headers = names.Select(Function(name, index) New Cell With {
            .CellReference = ExcelCell.LocalCellAddress(0, index),
            .DataType = CellValues.InlineString, .InlineString = New InlineString(New Text(name))
        })
        Dim rows As New SheetData(New Row(headers) With {.RowIndex = 1UI})
        For index = 0 To 1
            Dim cells As New List(Of Cell) From {
                New Cell With {.CellReference = ExcelCell.LocalCellAddress(index + 1, 0),
                    .DataType = CellValues.InlineString, .InlineString = New InlineString(New Text(If(index = 0, "A", "B")))}
            }
            Dim numbers = {If(index = 0, 10, 20), index + 1, 6 + index * 2, 0}
            For column = 0 To numbers.Length - 1
                cells.Add(New Cell With {.CellReference = ExcelCell.LocalCellAddress(index + 1, column + 1),
                    .CellValue = New CellValue(numbers(column).ToString(CultureInfo.InvariantCulture))})
            Next
            rows.Append(New Row(cells) With {.RowIndex = CUInt(index + 2)})
        Next
        If includeTotals Then
            rows.Append(New Row(New Cell With {.CellReference = "B4",
                .CellFormula = New CellFormula("SUM([Amount])")}) With {.RowIndex = 4UI})
        End If
        Dim tablePart = sheet.AddNewPart(Of TableDefinitionPart)()
        Dim columns As New TableColumns(names.Select(Function(name, index) New TableColumn With {
            .Id = CUInt(index + 1), .Name = name
        })) With {.Count = CUInt(names.Length)}
        tablePart.Table = New Table(columns) With {
            .Id = 1UI, .Name = "Equipe", .DisplayName = "Equipe", .Reference = If(includeTotals, "A1:E4", "A1:E3"),
            .TotalsRowCount = If(includeTotals, 1UI, 0UI)
        }
        sheet.Worksheet = New Worksheet(rows,
            New TableParts(New TablePart With {.Id = sheet.GetIdOfPart(tablePart)}) With {.Count = 1UI})
    End Sub

End Class
