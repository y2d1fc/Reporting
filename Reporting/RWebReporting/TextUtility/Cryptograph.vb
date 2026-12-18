
Option Strict Off

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Text
Imports System.Threading.Tasks
Imports Microsoft.VisualBasic

Namespace TextUtility
    Public Class Cryptograph
        Private Const PASSWORD_DEFAULT As String = "RWEB"

        

        Private Function Crypt(ByVal pText As String, ByVal pPassword As String) As String
            Dim sResult As String = String.Empty
            Dim iCounter As Integer
            Dim iAsc As Integer
            Dim sChart As Char
            Dim sUpdate As String = String.Empty

            iCounter = 0
            For intI As Integer = 0 To pText.Length - 1
                iAsc = Strings.Asc(pPassword.Substring(iCounter, 1))
                iCounter += 1
                If iCounter >= pPassword.Length - 1 Then
                    iCounter = 0
                End If

                'sChart = Strings.Chr(CInt(Strings.Asc(pText.Substring(intI, 1)) ^ iAsc))
                sChart = Microsoft.VisualBasic.Strings.Chr(Microsoft.VisualBasic.Strings.Asc(pText.Substring(intI, 1)) + 10)
                sUpdate = sUpdate + sChart
                sResult = sUpdate + pText.Substring(intI + 1, pText.Length - (intI + 1))
            Next

            Return sResult
        End Function

        Private Function CryptDesc(ByVal pText As String, ByVal pPassword As String) As String
            Dim sResult As String = String.Empty
            Dim iCounter As Integer
            Dim iAsc As Integer
            Dim sChart As Char
            Dim sUpdate As String = String.Empty

            iCounter = 0
            For intI As Integer = 0 To pText.Length - 1
                iAsc = Strings.Asc(pPassword.Substring(iCounter, 1))
                iCounter += 1
                If iCounter >= pPassword.Length - 1 Then
                    iCounter = 0
                End If

                'sChart = Strings.Chr(CInt(Strings.Asc(pText.Substring(intI, 1)) ^ iAsc))
                sChart = Microsoft.VisualBasic.Strings.Chr(Microsoft.VisualBasic.Strings.Asc(pText.Substring(intI, 1)) - 10)
                sUpdate = sUpdate + sChart
                sResult = sUpdate + pText.Substring(intI + 1, pText.Length - (intI + 1))
            Next

            Return sResult
        End Function

        Public Function Encrypt(ByVal pText As String, Optional ByVal pPassword As String = "") As String
            Dim sResult As String
            Dim sEncrypt As String
            If pPassword = String.Empty Then
                pPassword = PASSWORD_DEFAULT
            End If

            sEncrypt = Crypt(pText, pPassword)
            sResult = String.Empty

            sResult = ConvertStringToHex(sEncrypt)

            Return sResult
        End Function

        Public Function Decrypt(ByVal pText As String, Optional ByVal pPassword As String = "") As String
            Dim sTemp As String
            If pPassword = String.Empty Then
                pPassword = PASSWORD_DEFAULT
            End If

            sTemp = String.Empty
            sTemp = ConvertHexToString(pText)

            Return CryptDesc(sTemp, pPassword)
        End Function

        Private Function ConvertStringToHex(ByVal asciiString As String) As String
            Dim hex As String = ""
            For Each c As Char In asciiString
                Dim tmp As Integer = AscW(c)

                hex += String.Format("{0:x2}", CUInt(System.Convert.ToUInt32(tmp.ToString())))
            Next
            Return hex
        End Function

        Private Function ConvertHexToString(ByVal HexValue As String) As String
            Dim lengthChar As Integer = 16
            Dim StrValue As String = ""

            While HexValue.Length > 0
                StrValue += System.Convert.ToChar(System.Convert.ToUInt32(HexValue.Substring(0, 2), lengthChar)).ToString()
                HexValue = HexValue.Substring(2, HexValue.Length - 2)
            End While

            Return StrValue
        End Function

        Public Function EncryptPassword(ByVal pText As String, Optional ByVal pPassword As String = "") As String
            Dim sResult As String
            Dim sEncrypt As String

            If pPassword = String.Empty Then
                pPassword = PASSWORD_DEFAULT
            End If

            sEncrypt = Crypt(pText, pPassword)
            sResult = sEncrypt

            Return sResult
        End Function

        Public Function DecryptPassword(ByVal pText As String, Optional ByVal pPassword As String = "") As String
            If pPassword = String.Empty Then
                pPassword = PASSWORD_DEFAULT
            End If

            Return Crypt(pText, pPassword)
        End Function
        
    End Class
End Namespace
