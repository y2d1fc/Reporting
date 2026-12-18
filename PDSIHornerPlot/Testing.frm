VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Calculate"
      Height          =   465
      Left            =   1725
      TabIndex        =   2
      Top             =   1545
      Width           =   1605
   End
   Begin VB.Label Label2 
      Caption         =   "Label1"
      Height          =   240
      Left            =   2010
      TabIndex        =   1
      Top             =   570
      Width           =   1395
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   240
      Left            =   2040
      TabIndex        =   0
      Top             =   180
      Width           =   1395
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
    Dim objHornerPlot As New clsHornerPlot

    With objHornerPlot
        .ConnectionString = "Provider=SQLOLEDB.1;Persist Security Info=False;Data Source=ACER-PC\SQL_2008;Initial Catalog=RWEB514Cha;User ID=RWEB_Login;Password=power"
        .HoleId = "a58c7ea7-bf1b-4e2d-a666-9703ad841a60"
        .WellId = "e31d8f12-0a64-4e75-9ea1-8a7a801baf3e"

        .DisplayUnits = "MetricUnits_Id" ' "ImperialUnits_Id" ' "MetricUnits_Id" ' "InternalUnits_Id" 'UnitId ' "MetricUnits_Id"
        .DisplayOption = DisplayOptionEnum.doGeothermalData
        .TemperatureOption = TemperatureOptionEnum.toUseSeabed
        .ReturnedDataOption = ReturnedDataOptionEnum.rdHorner
        .ApplicationOption = ApplicationOptionEnum.apRWEBReporting
        .GeothermalGradientOption = GeothermalGradientOptionEnum.ggCorrectionTemperature
        .Calculate

        Dim hornerTempArray() As Variant
        hornerTempArray = .HornerTemperatureArray
        Dim hornerModTempArray() As Variant
        hornerModTempArray = .HornerModTemperatureArray
        
        Dim intCount As Integer
        Dim dHornerTemp As Double
        Dim dHornerModTemp As Double
        
        If .CountBaris >= 0 Then
            For intCount = 0 To .CountBaris
                If hornerTempArray(intCount) = Null Then
                    dHornerTemp = 0
                Else
                    dHornerTemp = CDbl(hornerTempArray(intCount))
                End If

                If hornerModTempArray(intCount) = Null Then
                    dHornerModTemp = 0
                Else
                    dHornerModTemp = CDbl(hornerModTempArray(intCount))
                End If
                
                MsgBox ("Horner Temperature: " & CStr(dHornerTemp) & ", Horner Mod Temperature: " & CStr(dHornerModTemp))
            Next
        End If
    End With
End Sub
