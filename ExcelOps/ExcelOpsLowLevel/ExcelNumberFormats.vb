Namespace ExcelOps
    Friend NotInheritable Class ExcelNumberFormats
        Private Sub New()
        End Sub

        Private Shared ReadOnly BuiltInFormats As New Dictionary(Of UInteger, String) From {
            {1UI, "0"}, {2UI, "0.00"}, {3UI, "#,##0"}, {4UI, "#,##0.00"},
            {9UI, "0%"}, {10UI, "0.00%"}, {11UI, "0.00E+00"}, {12UI, "# ?/?"}, {13UI, "# ??/??"},
            {14UI, "mm-dd-yy"}, {15UI, "d-mmm-yy"}, {16UI, "d-mmm"}, {17UI, "mmm-yy"},
            {18UI, "h:mm AM/PM"}, {19UI, "h:mm:ss AM/PM"}, {20UI, "h:mm"}, {21UI, "h:mm:ss"},
            {22UI, "m/d/yy h:mm"}, {37UI, "#,##0 ;(#,##0)"}, {38UI, "#,##0 ;[Red](#,##0)"},
            {39UI, "#,##0.00;(#,##0.00)"}, {40UI, "#,##0.00;[Red](#,##0.00)"},
            {45UI, "mm:ss"}, {46UI, "[h]:mm:ss"}, {47UI, "mmss.0"}, {48UI, "##0.0"}, {49UI, "@"}
        }

        Friend Shared Function BuiltInFormatCode(id As UInteger) As String
            Dim code As String = Nothing
            Return If(BuiltInFormats.TryGetValue(id, code), code, "General")
        End Function
    End Class
End Namespace
