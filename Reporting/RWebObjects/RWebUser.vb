

<CLSCompliant(True)>
Public Class RWebUser

    Public Enum SecurityType
        NotSet = 0
        Admin = 1
        Ops = 2
        Well = 3
        General = 4

    End Enum

    'Public Sub New(ByVal usr As tblSecurity_User)
    '    UserId = usr.Sec_User.ToString
    '    UserName = usr.sec_UserName
    '    UserSecurityLevel = New SecurityLevel(usr)
    '    Remarks = usr.sec_Remarks
    '    UserPassword = EncryptDecryptSameSize(Trim(usr.sec_Password))
    '    _adUser = usr.sec_ADUsers
    '    _securityAccess = usr.sec_Access
    '    DateCreated = usr.sec_DateCreated
    '    UsrSecurityType = usr.sec_Level

    'End Sub


    Public Sub New(ByVal usr As DataRow)

        UserId = usr("Sec_User").ToString

        UserName = CStr(BaseClass.CToString(usr("sec_UserName")))
        UserSecurityLevel = New SecurityLevel(usr)
        If Not IsDBNull(usr("sec_Remarks")) Then
            Remarks = CStr(usr("sec_Remarks"))
        End If
        If Not IsDBNull(usr("sec_ADUsers")) Then
            _adUser = CStr(usr("sec_ADUsers"))
        End If
        If Not IsDBNull(usr("sec_Password")) Then
            UserPassword = EncryptDecryptSameSize(Trim(CStr(usr("sec_Password"))))
        End If

        If Not IsDBNull(usr("sec_Access")) Then
            _securityAccess = CInt(usr("sec_Access"))
        End If
        If Not IsDBNull(usr("sec_DateCreated")) Then
            DateCreated = CDate(usr("sec_DateCreated"))
        End If
        If Not IsDBNull(usr("sec_Level")) Then
            UsrSecurityType = CType(usr("sec_Level"), SecurityType)
        End If


    End Sub

    Private _usrSecurityType As SecurityType
    Private _userID As String
    Private _userName As String
    Private _userSecurityLevel As SecurityLevel
    Private _remarks As String
    Private _userPassword As String
    Private _adUser As String
    Private _securityAccess As Integer
    Private _dateCreated As Date
    Private _isDataCorrupted As Boolean = False

    Public Property UserSecurityLevel() As SecurityLevel
        Get
            Return _userSecurityLevel
        End Get
        Set(ByVal value As SecurityLevel)
            _userSecurityLevel = value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _dateCreated
        End Get
        Set(ByVal value As Date)
            _dateCreated = value
        End Set
    End Property

    Public Property UserName() As String
        Get
            Return _userName
        End Get
        Set(ByVal value As String)
            _userName = value
        End Set
    End Property

    Public Property UserPassword() As String
        Get
            Return _userPassword
        End Get
        Set(ByVal value As String)
            _userPassword = value
        End Set
    End Property

    Public Property Remarks() As String
        Get
            Return _remarks
        End Get
        Set(ByVal value As String)
            _remarks = value
        End Set
    End Property

    Public Property UserId() As String
        Get
            Return _userID
        End Get
        Set(ByVal value As String)
            _userID = value
        End Set
    End Property

    Public Property UsrSecurityType() As SecurityType
        Get
            Return _usrSecurityType
        End Get
        Set(ByVal value As SecurityType)
            _usrSecurityType = value
        End Set
    End Property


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

        Dim result As String = ByteArrayToStr(bytReturn)

        Return result
    End Function

    Public Shared Function StrToByteArray(ByVal str As String) As Byte()
        Dim encoding As New System.Text.UnicodeEncoding()
        Return encoding.GetBytes(str)
    End Function


    Public Shared Function ByteArrayToStr(ByVal bytText() As Byte) As String
        Dim str As String
        Dim enc As New System.Text.UnicodeEncoding()
        str = enc.GetString(bytText)
        Return str
    End Function
End Class
