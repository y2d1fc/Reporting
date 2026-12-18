<CLSCompliant(True)>
Public Class TableLU_Unit_Categories
    Public Sub New()

    End Sub

    Public Sub New(ByVal row As DataRow)

        If Not IsDBNull(row("Unit_Cat_ID")) Then
            Unit_Cat_ID = CInt(row("Unit_Cat_ID"))
        End If

        If Not IsDBNull(row("Unit_Cat_Name")) Then
            Unit_Cat_Name = CStr(row("Unit_Cat_Name"))
        End If
    End Sub

    Public Property Unit_Cat_ID As Integer
    Public Property Unit_Cat_Name As String
End Class
