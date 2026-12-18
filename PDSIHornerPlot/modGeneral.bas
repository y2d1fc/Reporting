Attribute VB_Name = "modGeneral"
Option Explicit

Public Cur_DisplayUnit As String
Public stbl As String

Public Function SqlGUID(ByVal sTxt As String) As String
    sTxt = Replace(sTxt, "{", "")
    SqlGUID = "'" & Replace(sTxt, "}", "") & "'"
End Function

Public Function SqlChar(ByVal sTxt As String) As String
      SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
End Function

Public Function Intercept(ByRef sng_YArray() As Double, ByRef sng_XArray() As Double, ByRef Slope As Double) As Double
'Calculates the point at which a line will intersect the y-axis by using
'existing x-values and y-values
'
'this Code calculates a linear regression using the points of two Arrays (Y,X)
'and gives back slope and Y-interception of the straight line
Dim sng_XSum As Double, sng_YSum As Double, sng_XQuadSum As Double   ', sng_YQuadSum as Double
Dim sng_XYProdSum As Double, sng_Fract As Double
Dim lng_Index As Long, ValuesCounts As Long, sng_Zaehler As Double
Dim lowLimInd As Long, uppLimInd As Long

   lowLimInd = LBound(sng_XArray)
   uppLimInd = UBound(sng_XArray)
    
   ValuesCounts = uppLimInd - lowLimInd + 1
    
   For lng_Index = lowLimInd To uppLimInd
      sng_XSum = sng_XSum + sng_XArray(lng_Index)
      sng_YSum = sng_YSum + sng_YArray(lng_Index)
      sng_XQuadSum = sng_XQuadSum + sng_XArray(lng_Index) ^ 2
      sng_XYProdSum = sng_XYProdSum + sng_YArray(lng_Index) * sng_XArray(lng_Index)
   Next
   
   sng_Fract = ValuesCounts * sng_XQuadSum - (sng_XSum ^ 2)
   If sng_Fract <> 0 Then
      Slope = ((ValuesCounts * sng_XYProdSum) - (sng_XSum * sng_YSum)) / sng_Fract
   Else
      Slope = 0
   End If
   
   Intercept = (sng_YSum / ValuesCounts) - (Slope * (sng_XSum / ValuesCounts))
End Function

Function ShellCorrectedTemp(ByVal sFirstTemp As Double, ByVal strConnection As String) As Double
   Dim cu As PDSIUOM.uom
   Dim sUnit As String
   Dim bUseDegF As Boolean

   Set cu = New PDSIUOM.uom
   cu.ConnectionString = strConnection
   cu.Load cu.ConnectionString, Cur_DisplayUnit
   
   sUnit = cu.Label("Wireline_Run_Table", "Max_BHT")
   If sUnit = "°F" Or sUnit = "degF" Then
      bUseDegF = True
   End If
   
   If bUseDegF Then
      sFirstTemp = FahrenheitToCelcius(sFirstTemp)
   End If
   
   If sFirstTemp < 50 Then
      ShellCorrectedTemp = sFirstTemp + (sFirstTemp / 50 * 15)
   ElseIf sFirstTemp < 100 Then
      ShellCorrectedTemp = sFirstTemp + ((sFirstTemp - 50) / 50 * 15) + 15
   ElseIf sFirstTemp < 200 Then
      ShellCorrectedTemp = sFirstTemp + ((sFirstTemp - 100) / 50 * 5) + 30
   End If
   
   If bUseDegF Then
      ShellCorrectedTemp = CelciusToFahrenheit(ShellCorrectedTemp)
   End If
End Function

Public Function FahrenheitToCelcius(ByVal degF As Double) As Double
   FahrenheitToCelcius = (5 * (degF - 32)) / 9
End Function

Public Function CelciusToFahrenheit(ByVal degC As Double) As Double
   CelciusToFahrenheit = ((degC * 9) / 5) + 32
End Function



