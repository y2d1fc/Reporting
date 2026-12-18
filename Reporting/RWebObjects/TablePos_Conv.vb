<CLSCompliant(True)>
Public Class TablePos_Conv
    Public Sub New()

    End Sub

    Public Sub New(ByVal row As DataRow)

        If Not IsDBNull(row("ref_customary_unit_of_measure")) Then
            ref_customary_unit_of_measure = CStr(row("ref_customary_unit_of_measure"))
        End If
        If Not IsDBNull(row("ref_si_unit_of_measure")) Then
            ref_si_unit_of_measure = CStr(row("ref_si_unit_of_measure"))
        End If
        If Not IsDBNull(row("factor_a")) Then
            factor_a = CDbl(row("factor_a"))
        End If
        If Not IsDBNull(row("factor_b")) Then
            factor_b = CDbl(row("factor_b"))
        End If
        If Not IsDBNull(row("factor_c")) Then
            factor_c = CDbl(row("factor_c"))
        End If
        If Not IsDBNull(row("factor_d")) Then
            factor_d = CDbl(row("factor_d"))
        End If
        If Not IsDBNull(row("Unit_Id")) Then
            Unit_Id = CInt(row("Unit_Id"))
        End If

    End Sub


    Public Property ref_customary_unit_of_measure As String
    Public Property ref_si_unit_of_measure As String
    Public Property factor_a As Double
    Public Property factor_b As Double
    Public Property factor_c As Double
    Public Property factor_d As Double
    Public Property Unit_Id As Integer
End Class
