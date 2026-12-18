<CLSCompliant(True)>
Public Class TableUnitConversion
    Public Sub New()

    End Sub

    Public Sub New(ByVal row As DataRow)

        If Not IsDBNull(row("API_Units_Id")) Then
            API_Units_ID = CInt(row("API_Units_Id"))
        End If

        If Not IsDBNull(row("CustomUnits_ID")) Then
            CustomUnits_ID = CInt(row("CustomUnits_ID"))
        End If

        If Not IsDBNull(row("FieldName")) Then
            FieldName = CStr(row("FieldName"))
        End If

        If Not IsDBNull(row("HasNoUnits")) Then
            HasNoUnits = CBool(row("HasNoUnits"))
        End If

        If Not IsDBNull(row("ImperialUnits_Id")) Then
            ImperialUnits_Id = CInt(row("ImperialUnits_Id"))
        End If

        If Not IsDBNull(row("InternalUnits_Id")) Then
            InternalUnits_Id = CInt(row("InternalUnits_Id"))
        End If

        If Not IsDBNull(row("MetricUnits_Id")) Then
            MetricUnits_Id = CInt(row("MetricUnits_Id"))
        End If

        If Not IsDBNull(row("TableName")) Then
            TableName = CStr(row("TableName"))
        End If

        If Not IsDBNull(row("Unit_Cat_ID")) Then
            Unit_Cat_ID = CInt(row("Unit_Cat_ID"))
        End If


    End Sub

    Public Property API_Units_ID As Integer
    Public Property CustomUnits_ID As Integer
    Public Property FieldName As String
    Public Property HasNoUnits As Boolean
    Public Property ImperialUnits_Id As Integer
    Public Property InternalUnits_Id As Integer
    Public Property MetricUnits_Id As Integer
    Public Property TableName As String
    Public Property Unit_Cat_ID As Integer

End Class
