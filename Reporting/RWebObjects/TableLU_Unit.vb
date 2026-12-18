<CLSCompliant(True)>
Public Class TableLU_Unit
    Public Sub New()

    End Sub

    Public Sub New(ByVal row As DataRow)

        If Not IsDBNull(row("LU_ID")) Then
            LU_ID = CInt(row("LU_ID"))
        End If

        If Not IsDBNull(row("Unit_Id")) Then
            Unit_Id = CInt(row("Unit_Id"))
        End If

        If Not IsDBNull(row("Unit_Cat_Id")) Then
            Unit_Cat_Id = CInt(row("Unit_Cat_Id"))
        End If

        If Not IsDBNull(row("Unit_Name")) Then
            Unit_Name = CStr(row("Unit_Name"))
        End If

        If Not IsDBNull(row("Unit_LongName")) Then
            Unit_LongName = CStr(row("Unit_LongName"))
        End If

        If Not IsDBNull(row("SI_Flag")) Then
            SI_Flag = CBool(row("SI_Flag"))
        End If
    End Sub


    Public Property LU_ID As Integer
    Public Property Unit_Id As Integer
    Public Property Unit_Cat_Id As Integer
    Public Property Unit_Name As String
    Public Property Unit_LongName As String
    Public Property SI_Flag As Boolean



End Class
