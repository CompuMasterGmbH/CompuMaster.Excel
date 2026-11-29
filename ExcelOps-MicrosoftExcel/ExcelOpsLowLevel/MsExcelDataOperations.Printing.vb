Imports System.IO
Imports System.Runtime.InteropServices
Imports MsExcel = Microsoft.Office.Interop.Excel

Namespace Global.CompuMaster.Excel.ExcelOps

    Partial Public Class MsExcelDataOperations

        ''' <inheritdoc/>
        ''' <remarks>Uses Microsoft Excel native PDF export.</remarks>
        Public Overrides Sub ExportWorkbookToPdf(filePath As String, Optional fromPageIndex As Integer? = Nothing,
                                                 Optional toPageIndex As Integer? = Nothing, Optional ignorePrintAreas As Boolean = False)
            Dim path = GetPrintOutputPath(filePath, NameOf(filePath))
            Dim pages = GetPrintPages(fromPageIndex, toPageIndex)
            Workbook.ExportAsFixedFormat(MsExcel.XlFixedFormatType.xlTypePDF, path,
                IgnorePrintAreas:=ignorePrintAreas, From:=pages.First, [To]:=pages.Last, OpenAfterPublish:=False)
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Supports worksheets and chart sheets through Microsoft Excel native PDF export.</remarks>
        Public Overrides Sub ExportSheetToPdf(sheetName As String, filePath As String, Optional fromPageIndex As Integer? = Nothing,
                                              Optional toPageIndex As Integer? = Nothing, Optional ignorePrintAreas As Boolean = False)
            Dim path = GetPrintOutputPath(filePath, NameOf(filePath))
            Dim pages = GetPrintPages(fromPageIndex, toPageIndex)
            Dim sheet = GetPrintableSheet(sheetName)
            Dim worksheet = TryCast(sheet, MsExcel.Worksheet)
            If worksheet IsNot Nothing Then
                worksheet.ExportAsFixedFormat(MsExcel.XlFixedFormatType.xlTypePDF, path,
                    IgnorePrintAreas:=ignorePrintAreas, From:=pages.First, [To]:=pages.Last, OpenAfterPublish:=False)
            Else
                DirectCast(sheet, MsExcel.Chart).ExportAsFixedFormat(MsExcel.XlFixedFormatType.xlTypePDF, path,
                    From:=pages.First, [To]:=pages.Last, OpenAfterPublish:=False)
            End If
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Use Excel's full active-printer name when selecting a printer. The printer driver determines the format when printing to a file.</remarks>
        Public Overrides Sub PrintWorkbook(Optional printerName As String = Nothing, Optional copies As Integer = 1,
                                           Optional fromPageIndex As Integer? = Nothing, Optional toPageIndex As Integer? = Nothing,
                                           Optional ignorePrintAreas As Boolean = False, Optional printToFilePath As String = Nothing)
            Dim pages = GetPrintPages(fromPageIndex, toPageIndex)
            Dim output = GetPrinterOutput(printerName, copies, printToFilePath)
            Workbook.PrintOutEx(From:=pages.First, [To]:=pages.Last, Copies:=copies, ActivePrinter:=output.Printer,
                PrintToFile:=printToFilePath IsNot Nothing, PrToFileName:=output.FilePath, IgnorePrintAreas:=ignorePrintAreas)
        End Sub

        ''' <inheritdoc/>
        ''' <remarks>Supports worksheets and chart sheets. Use Excel's full active-printer name when selecting a printer. The printer driver determines the file format, and a chart sheet has no worksheet print area.</remarks>
        Public Overrides Sub PrintSheet(sheetName As String, Optional printerName As String = Nothing, Optional copies As Integer = 1,
                                        Optional fromPageIndex As Integer? = Nothing, Optional toPageIndex As Integer? = Nothing,
                                        Optional ignorePrintAreas As Boolean = False, Optional printToFilePath As String = Nothing)
            Dim pages = GetPrintPages(fromPageIndex, toPageIndex)
            Dim output = GetPrinterOutput(printerName, copies, printToFilePath)
            Dim sheet = GetPrintableSheet(sheetName)
            Dim worksheet = TryCast(sheet, MsExcel.Worksheet)
            If worksheet IsNot Nothing Then
                worksheet.PrintOutEx(From:=pages.First, [To]:=pages.Last, Copies:=copies, ActivePrinter:=output.Printer,
                    PrintToFile:=printToFilePath IsNot Nothing, PrToFileName:=output.FilePath, IgnorePrintAreas:=ignorePrintAreas)
            Else
                DirectCast(sheet, MsExcel.Chart).PrintOutEx(From:=pages.First, [To]:=pages.Last, Copies:=copies, ActivePrinter:=output.Printer,
                    PrintToFile:=printToFilePath IsNot Nothing, PrToFileName:=output.FilePath)
            End If
        End Sub

        Private Function GetPrintableSheet(sheetName As String) As Object
            If String.IsNullOrWhiteSpace(sheetName) Then Throw New ArgumentException("Specify an Excel sheet name.", NameOf(sheetName))
            Dim sheet As Object
            Try
                sheet = Workbook.Sheets.Item(sheetName)
            Catch ex As COMException When ex.HResult = &H8002000B
                Throw New ArgumentException("Sheet not found: " & sheetName, NameOf(sheetName), ex)
            End Try
            If Not TypeOf sheet Is MsExcel.Worksheet AndAlso Not TypeOf sheet Is MsExcel.Chart Then
                Throw New NotSupportedException("Printing requires an Excel worksheet or chart sheet.")
            End If
            Return sheet
        End Function

        Private Shared Function GetPrintPages(fromPageIndex As Integer?, toPageIndex As Integer?) As (First As Object, Last As Object)
            Dim first = ToExcelPrintPage(fromPageIndex, NameOf(fromPageIndex))
            Dim last = ToExcelPrintPage(toPageIndex, NameOf(toPageIndex))
            If fromPageIndex.HasValue AndAlso toPageIndex.HasValue AndAlso fromPageIndex.Value > toPageIndex.Value Then
                Throw New ArgumentException("The last page must follow or equal the first page.", NameOf(toPageIndex))
            End If
            Return (first, last)
        End Function

        Private Shared Function ToExcelPrintPage(pageIndex As Integer?, parameterName As String) As Object
            If Not pageIndex.HasValue Then Return Type.Missing
            If pageIndex.Value < 0 OrElse pageIndex.Value = Integer.MaxValue Then Throw New ArgumentOutOfRangeException(parameterName)
            Return pageIndex.Value + 1
        End Function

        Private Shared Function GetPrintOutputPath(filePath As String, parameterName As String) As String
            If String.IsNullOrWhiteSpace(filePath) Then Throw New ArgumentException("Specify an output file path.", parameterName)
            Return Path.GetFullPath(filePath)
        End Function

        Private Shared Function GetPrinterOutput(printerName As String, copies As Integer, printToFilePath As String) As (Printer As Object, FilePath As Object)
            If copies < 1 Then Throw New ArgumentOutOfRangeException(NameOf(copies))
            If printerName IsNot Nothing AndAlso String.IsNullOrWhiteSpace(printerName) Then
                Throw New ArgumentException("Specify an Excel printer name or omit it to use the active printer.", NameOf(printerName))
            End If
            Dim printerArgument As Object = If(printerName Is Nothing, Type.Missing, CObj(printerName))
            Dim pathArgument As Object = If(printToFilePath Is Nothing, Type.Missing, CObj(GetPrintOutputPath(printToFilePath, NameOf(printToFilePath))))
            Return (printerArgument, pathArgument)
        End Function

    End Class

End Namespace
