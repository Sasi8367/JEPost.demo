Public Class ClsJepost
    Public Class headecls
        Public Property TaxDate As Date
        Public Property DocDate As Date
        Public Property DocDueDate As Date

        Public Property DocNo As String
        Public Property lines As List(Of Clsjeline)
    End Class

    Public Class Clsjeline
        Public Property AccountCode As String

        Public Property Debit As Double

        Public Property Credit As Double
        Public Property SubLines As List(Of SubLine)
    End Class
    Public Class SubLine
        Public Property AccountCode As String
        Public Property Credit As Double

    End Class

End Class
