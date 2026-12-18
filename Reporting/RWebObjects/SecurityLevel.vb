

<CLSCompliant(True)>
Public Class SecurityLevel

    Public Sub New(ByVal usr As DataRow)
        If Not IsDBNull(usr("sec_Level")) Then
            SetSecurityLevel(CType(usr("sec_Level"), SecurityLevel))
        End If

    End Sub

    Public Enum SecurityLevel
        Admin = 1
        Operations = 2
        Wellsite = 3
        General = 4
        DemoUser = 9
    End Enum

    Private menmSecurityLevel As SecurityLevel
    Private mstrLevelName As String
    Private mintLevel As Integer
    Private mintReadAccessMask As Integer
    Private mintWriteAccessMask As Integer
    Private mlngUserAccessMask As Long
    Private IsExpress As Boolean = False

    Public ReadOnly Property LevelName() As String
        Get
            Return mstrLevelName
        End Get
    End Property

    Public ReadOnly Property Level() As String
        Get
            Return CStr(menmSecurityLevel)
        End Get
    End Property

    Public Sub SetSecurityLevel(ByVal Value As SecurityLevel)

        menmSecurityLevel = Value
        Select Case menmSecurityLevel
            Case SecurityLevel.Admin
                mstrLevelName = "ADMIN"
                If IsExpress Then
                    mintReadAccessMask = &H2613
                Else
                    mintReadAccessMask = &H2FFF
                End If
                mintWriteAccessMask = &H2000
                mlngUserAccessMask = &H1
            Case SecurityLevel.Operations
                mstrLevelName = "OPS"
                If IsExpress Then
                    mintReadAccessMask = &H5613
                    mintWriteAccessMask = &H5613
                Else
                    'Standard Ops
                    mintReadAccessMask = &H5FFF
                    mintWriteAccessMask = &H5FFF
                End If
                mlngUserAccessMask = &H6FE
            Case SecurityLevel.Wellsite
                mstrLevelName = "WELL SITE"
                If IsExpress Then
                    mintReadAccessMask = &H5613
                    mintWriteAccessMask = &H5613
                Else
                    mintReadAccessMask = &H4FFF
                    mintWriteAccessMask = &H4FFF
                End If
                mlngUserAccessMask = &HFC
            Case SecurityLevel.General
                mstrLevelName = "GENERAL"
                If IsExpress Then
                    mintReadAccessMask = &H2613
                Else
                    mintReadAccessMask = &HFFF
                End If
                mintWriteAccessMask = &H0
                mlngUserAccessMask = &HA4
            Case SecurityLevel.DemoUser
                '5.11.4: Not used?
                mstrLevelName = "DEMO USER"
                mintReadAccessMask = &H5FFF
                mintWriteAccessMask = &H0
                mlngUserAccessMask = &H6FE
        End Select

    End Sub


End Class
