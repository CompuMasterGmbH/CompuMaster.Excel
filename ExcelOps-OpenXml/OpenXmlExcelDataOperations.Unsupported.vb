Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function UnsupportedOperation(operation As String) As NotSupportedException
            Return New NotSupportedException(operation & " is not supported by the " & EngineName & " engine.")
        End Function


    End Class

End Namespace
