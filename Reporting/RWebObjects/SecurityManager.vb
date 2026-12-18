Public Class SecurityManager

    Public Function EncryptDecryptSameSize(ByVal strText As String) As String
        Dim lngCount As Integer
        Dim bytText() As Byte

        bytText = StrToByteArray(strText)

        'Create byte of array with same length
        Dim bytReturn() As Byte
        bytReturn = StrToByteArray(strText)

        For lngCount = 0 To UBound(bytReturn)
            If lngCount Mod 2 = 0 Then
                bytReturn(lngCount) = bytText(lngCount) Xor CByte(237)
            Else
                bytReturn(lngCount) = bytText(lngCount) Xor CByte(237)
            End If
        Next lngCount

        Return ByteArrayToStr(bytReturn)
    End Function


    Public Shared Function StrToByteArray(ByVal str As String) As Byte()
        Dim encoding As New System.Text.ASCIIEncoding()
        Return encoding.GetBytes(str)
    End Function


    Public Shared Function ByteArrayToStr(ByVal bytText() As Byte) As String
        Dim str As String
        Dim enc As New System.Text.ASCIIEncoding()
        str = enc.GetString(bytText)
        Return str
    End Function

End Class
