Imports System.IO
Imports System.Runtime.InteropServices
Imports MsExcel = Microsoft.Office.Interop.Excel

Namespace Global.CompuMaster.Excel.ExcelOps

    Partial Public Class MsExcelDataOperations

        ''' <summary>Exports the workbook to PDF using Microsoft Excel.</summary>
        ''' <param name="filePath">The target path for the PDF.</param>
        ''' <param name="fromPageIndex">The zero-based first printed page, or <see langword="Nothing"/> to start at the first page.</param>
        ''' <param name="toPageIndex">The zero-based last printed page, or <see langword="Nothing"/> to include all remaining pages.</param>
        ''' <param name="ignorePrintAreas">Whether Excel ignores the configured print areas.</param>
        Public Sub ExportWorkbookToPdf(filePath As String, Optional fromPageIndex As Integer? = Nothing,
                                       Optional toPageIndex As Integer? = Nothing, Optional ignorePrintAreas As Boolean = False)
            Dim path = GetPrintOutputPath(filePath, NameOf(filePath))
            Dim pages = GetPrintPages(fromPageIndex, toPageIndex)
            Workbook.ExportAsFixedFormat(MsExcel.XlFixedFormatType.xlTypePDF, path,
                IgnorePrintAreas:=ignorePrintAreas, From:=pages.First, [To]:=pages.Last, OpenAfterPublish:=False)
        End Sub

        ''' <inheritdoc cref="ExportWorkbookToPdf(String, Integer?, Integer?, Boolean)"/>
        ''' <summary>Exports a worksheet or chart sheet to PDF using Microsoft Excel.</summary>
        ''' <param name="sheetName">The name of the worksheet or chart sheet.</param>
        Public Sub ExportSheetToPdf(sheetName As String, filePath As String, Optional fromPageIndex As Integer? = Nothing,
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

        ''' <summary>Submits the workbook for printing through Microsoft Excel.</summary>
        ''' <param name="printerName">The printer name in Excel's active-printer format, or <see langword="Nothing"/> to use Excel's active printer.</param>
        ''' <param name="copies">The number of copies.</param>
        ''' <param name="fromPageIndex">The zero-based first printed page, or <see langword="Nothing"/> to start at the first page.</param>
        ''' <param name="toPageIndex">The zero-based last printed page, or <see langword="Nothing"/> to include all remaining pages.</param>
        ''' <param name="ignorePrintAreas">Whether Excel ignores the configured print areas.</param>
        ''' <param name="printToFilePath">An optional path for the printer driver's output. The driver determines the file format.</param>
        Public Sub PrintWorkbook(Optional printerName As String = Nothing, Optional copies As Integer = 1,
                                 Optional fromPageIndex As Integer? = Nothing, Optional toPageIndex As Integer? = Nothing,
                                 Optional ignorePrintAreas As Boolean = False, Optional printToFilePath As String = Nothing)
            Dim pages = GetPrintPages(fromPageIndex, toPageIndex)
            Dim output = GetPrinterOutput(printerName, copies, printToFilePath)
            Workbook.PrintOutEx(From:=pages.First, [To]:=pages.Last, Copies:=copies, ActivePrinter:=output.Printer,
                PrintToFile:=printToFilePath IsNot Nothing, PrToFileName:=output.FilePath, IgnorePrintAreas:=ignorePrintAreas)
        End Sub

        ''' <inheritdoc cref="PrintWorkbook(String, Integer, Integer?, Integer?, Boolean, String)"/>
        ''' <summary>Submits a worksheet or chart sheet for printing through Microsoft Excel.</summary>
        ''' <param name="sheetName">The name of the worksheet or chart sheet.</param>
        ''' <remarks>A chart sheet has no worksheet print area.</remarks>
        Public Sub PrintSheet(sheetName As String, Optional printerName As String = Nothing, Optional copies As Integer = 1,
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
