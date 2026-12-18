Option Explicit On

Imports System.Windows.Forms
Imports RWebReporting.TextUtility
Imports System.IO
Imports System.Security.AccessControl
Imports RWeb.Infrastructure.Configuration





Public Class UserSettingManager
    Public Sub New()

    End Sub

    Public Function ValidMasterTemplateFolderLocation() As Boolean
        If Not String.IsNullOrEmpty(My.Settings.MasterTemplateFolderLocation) Then
            If My.Computer.FileSystem.DirectoryExists(My.Settings.MasterTemplateFolderLocation) Then
                Return True
            Else
                My.Settings.MasterTemplateFolderLocation = String.Empty
            End If
        End If

        If String.IsNullOrEmpty(My.Settings.MasterTemplateFolderLocation) Then
            'If Not SetMasterTemplateFolderLocation() Then
            '    Return False
            'Else
            '    Return True
            'End If

            'YFC 20130113
            If Not (SetMasterTemplateFolderLocation() = String.Empty) Then
                Return False
            Else
                Return True
            End If
            '-----------------------------------------------------------
        End If
    End Function

    Public Function ValidTemplateFolderLocation() As Boolean
        If Not String.IsNullOrEmpty(My.Settings.TemplatesFolderLocation) Then
            If My.Computer.FileSystem.DirectoryExists(My.Settings.TemplatesFolderLocation) Then
                Return True
            Else
                My.Settings.TemplatesFolderLocation = String.Empty
            End If
        End If

        If String.IsNullOrEmpty(My.Settings.TemplatesFolderLocation) Then
            'If Not SetTemplateFolderLocation() Then
            '    Return False
            'Else
            '    Return True
            'End If

            'YFC 20130113
            If Not (SetTemplateFolderLocation() = String.Empty) Then
                Return False
            Else
                Return True
            End If
            '--------------------------------------------------------
        End If
    End Function

    'Private TemplateDirectoryName As String = "Templates"
    'Private DailyTemplateDirectoryName As String = "DailyTemplates"
    'Private MasterTemplateDirectoryName As String = "MasterTemplates"
    'Private MasterDailyTemplateDirectoryName As String = "MasterDailyTemplates"

    Private LastTemplateDirectoryName As String = "Templates"

    Private TemplateDirectoryName As String = "WellReports"
    Private DailyTemplateDirectoryName As String = "DailyReports"
    Private MasterTemplateDirectoryName As String = "WellTemplates"
    Private MasterDailyTemplateDirectoryName As String = "DailyTemplates"

    'YFC 20220908 Add For Default Template Source From RWEB Application 
    Private DefaultTemplateDirectoryName As String = "DefaultTemplates"

    Public Function SetRootTemplateFolderLocation(ByVal defaultPath As String) As Boolean
        Dim fb As New FolderBrowserDialog

        fb.Reset()
        fb.Description = String.Format("Select the R-Web Reports Directory. Defaults to {0})", defaultPath)
        fb.ShowNewFolderButton = True
        'fb. = Environment.SpecialFolder.ProgramFiles


        If Not String.IsNullOrEmpty(defaultPath) Then
            fb.SelectedPath = defaultPath
        End If

        If fb.ShowDialog = Forms.DialogResult.OK Then
            My.Settings.TemplateRootDirectory = fb.SelectedPath

            Return SetupTemplateDirectories()

        End If
        Return False
    End Function


    'Public Function GetSettingFromRS(AppName As String, Optional pSection As String = "", Optional pKey As String = "", Optional pDefault As Object = "") As Object
    '    Dim strFilter As String
    '    Dim rsSettings As New ADODB.Recordset
    '    Dim result As Object = Nothing
    '    Dim strPathToSettings As String = String.Empty
    '    Dim strRWEBFolder As String = "RWEB"
    '    Dim strRWEBConfig As String = "RWEBConfig.adtg"

    '    strPathToSettings = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData) + "\" + strRWEBFolder + "\" + strRWEBConfig

    '    rsSettings.Open(Source:=strPathToSettings, _
    '                LockType:=ADODB.LockTypeEnum.adLockBatchOptimistic, _
    '                Options:=ADODB.CommandTypeEnum.adCmdFile)

    '    strFilter = "AppName='" & AppName & "'"
    '    If Not pSection Is Nothing Then
    '        strFilter = strFilter & " AND Section='" & pSection & "'"
    '    End If
    '    If Not pKey Is Nothing Then
    '        strFilter = strFilter & " AND Key='" & pKey & "'"
    '    End If

    '    With rsSettings
    '        If .RecordCount > 0 Then
    '            .Filter = strFilter
    '        End If
    '        If .RecordCount > 0 Then
    '            'GetSettingFromRS = !Setting
    '            If .Fields("Setting").ActualSize > 0 Then
    '                Dim bytTemp() As Byte
    '                bytTemp = CType(.Fields("Setting").GetChunk(.Fields("Setting").ActualSize), Byte())
    '                Dim strTemp As Object
    '                strTemp = bytTemp
    '                result = strTemp
    '            Else
    '                If pDefault Is Nothing Then
    '                    result = String.Empty
    '                Else
    '                    GetSettingFromRS = pDefault
    '                End If
    '            End If
    '        Else
    '            If pDefault Is Nothing Then
    '                result = String.Empty
    '            Else
    '                GetSettingFromRS = pDefault
    '            End If
    '        End If
    '        .Filter = ADODB.FilterGroupEnum.adFilterNone
    '    End With

    '    Return result
    'End Function

    'YFC 20250103 All Template in Folder Master Template, Master Daily Template dan Default Template Jika Update Path File in RWEB5
    Private Sub CopyFileMasterTemplate(ByVal pPathSource As String, ByVal pPathDestination As String)
        For Each foundFile As String In My.Computer.FileSystem.GetFiles(pPathSource)
            Dim splitFolder As String() = foundFile.Split(New Char() {"\"c})
            Dim intI As Integer = splitFolder.Count - 1
            Dim fileName = splitFolder(intI)
            
            My.Computer.FileSystem.CopyFile(foundFile, Path.Combine(pPathDestination, fileName), True)
        Next

    End Sub

    Public Shared Function GetPathReportingInRweb6Adtg() As String
        Dim reportingFilePath As String = ""
        Dim reportingDirectory As String = ""
        Dim configFilePath As String
        Dim sDBPath As String = String.Empty
        configFilePath = System.IO.Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                RWeb.Infrastructure.Constants.Settings.RWeb5SettingFolderName, RWeb.Infrastructure.Constants.Settings.RWeb5SettingFileName)
        'configFilePath = System.IO.Path.Combine(
        '        Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData),
        '        RWeb.Infrastructure.Constants.Settings.RWeb5SettingFolderName, RWeb.Infrastructure.Constants.Settings.RWeb5SettingFileName)
        RWeb5Configuration.Instance.Load(configFilePath)
        sDBPath = RWeb5Configuration.Instance.GetValue("Crystal Reports")
        Return sDBPath
    End Function

    Public Function SetupTemplateDirectories() As Boolean
        Try
            ''Always security dibuka
            'Dim info As DirectoryInfo = New DirectoryInfo(My.Settings.TemplateRootDirectory)
            'Dim security As DirectorySecurity = info.GetAccessControl()
            'security.AddAccessRule(New FileSystemAccessRule(System.Security.Principal.WindowsIdentity.GetCurrent().Name, FileSystemRights.FullControl, AccessControlType.Allow))
            'info.SetAccessControl(security)

            ''Always security dibuka
            'Dim info As DirectoryInfo = New DirectoryInfo(My.Settings.TemplateRootDirectory)
            'Dim security As DirectorySecurity = info.GetAccessControl()
            'security.AddAccessRule(New FileSystemAccessRule("Everyone", FileSystemRights.FullControl, AccessControlType.Allow))
            'info.SetAccessControl(security)



            '===========================================================================================
            'YFC 20250103 Selalu cek apakah ada perubahan dari adtg di rweb 5 untuk path reporting
            '===========================================================================================
            Dim sDBPath As String = String.Empty
            sDBPath = GetPathReportingInRweb6Adtg()

            

            If String.IsNullOrEmpty(My.Settings.TemplatesFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.TemplatesFolderLocation) Then ' OrElse My.Settings.TemplatesFolderLocation.Trim <> (sDBPath + TemplateDirectoryName).Trim Then
                Dim TemplateFolderLocation As String = sDBPath + TemplateDirectoryName
                Dim reportingFilePath As String = ""

                If Not My.Computer.FileSystem.DirectoryExists(TemplateFolderLocation) Then
                    My.Computer.FileSystem.CreateDirectory(TemplateFolderLocation)
                End If

                My.Settings.TemplatesFolderLocation = TemplateFolderLocation

                reportingFilePath = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), FileHandler.RWeb6SettingFolderName, FileHandler.ReportingSettingFileName)
                'reportingFilePath = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), FileHandler.RWeb6SettingFolderName, FileHandler.ReportingSettingFileName)
                GetSavePathReportingConfig(reportingFilePath, sDBPath, TemplateDirectoryName)
            End If

            'Dim info1 As DirectoryInfo = New DirectoryInfo("C:\ProgramData\RWEB\Reports\WellReports")
            'info1.Attributes = FileAttributes.Normal
            'Dim security1 As DirectorySecurity = info1.GetAccessControl()
            'security1.AddAccessRule(New FileSystemAccessRule("Everyone", FileSystemRights.FullControl, AccessControlType.Allow))
            'info1.SetAccessControl(security1)

            'If String.IsNullOrEmpty(My.Settings.TemplatesFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.TemplatesFolderLocation) Then
            '    Dim TemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + TemplateDirectoryName
            '    If Not My.Computer.FileSystem.DirectoryExists(TemplateFolderLocation) Then
            '        My.Computer.FileSystem.CreateDirectory(TemplateFolderLocation)
            '    End If
            '    My.Settings.TemplatesFolderLocation = TemplateFolderLocation

            '    GetSavePathReportingConfig(reportingFilePath, sDBPath, TemplateDirectoryName)
            'End If
            'Else
            ''Jika reporting.config belum ada maka dicreate reporting.config isi dengan file template yang sudah ada di setting
            'Dim reportingFilePath As String = ""
            'reportingFilePath = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), FileHandler.RWeb6SettingFolderName, FileHandler.ReportingSettingFileName)
            'reportingFilePath = Mid(reportingFilePath, 1, Len(reportingFilePath) - 17)

            'If Not My.Computer.FileSystem.DirectoryExists(reportingFilePath) Then
            '    GetSavePathReportingConfig()
            'End If
            'End If

            'If String.IsNullOrEmpty(My.Settings.TemplatesFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.TemplatesFolderLocation) Then
            '    Dim TemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + TemplateDirectoryName
            '    If Not My.Computer.FileSystem.DirectoryExists(TemplateFolderLocation) Then
            '        My.Computer.FileSystem.CreateDirectory(TemplateFolderLocation)
            '    End If
            '    My.Settings.TemplatesFolderLocation = TemplateFolderLocation
            'End If

            

            If String.IsNullOrEmpty(My.Settings.DailyTemplatesFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.DailyTemplatesFolderLocation) Then 'OrElse My.Settings.DailyTemplatesFolderLocation.Trim <> (sDBPath + DailyTemplateDirectoryName).Trim Then
                Dim DailyTemplateFolderLocation As String = sDBPath + DailyTemplateDirectoryName
                If Not My.Computer.FileSystem.DirectoryExists(DailyTemplateFolderLocation) Then
                    My.Computer.FileSystem.CreateDirectory(DailyTemplateFolderLocation)
                End If
                My.Settings.DailyTemplatesFolderLocation = DailyTemplateFolderLocation
                'Else
                '    My.Settings.DailyTemplatesFolderLocation = sDBPath + DailyTemplateDirectoryName
            End If

            'Dim info2 As DirectoryInfo = New DirectoryInfo(My.Settings.DailyTemplatesFolderLocation)
            'Dim security2 As DirectorySecurity = info2.GetAccessControl()
            'security2.AddAccessRule(New FileSystemAccessRule("Everyone", FileSystemRights.FullControl, AccessControlType.Allow))
            'info2.SetAccessControl(security2)
            

            If String.IsNullOrEmpty(My.Settings.MasterTemplateFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.MasterTemplateFolderLocation) Then ' OrElse My.Settings.MasterTemplateFolderLocation.Trim <> (sDBPath + MasterTemplateDirectoryName).Trim Then
                Dim MasterTemplateFolderLocation As String = sDBPath + MasterTemplateDirectoryName
                If Not My.Computer.FileSystem.DirectoryExists(MasterTemplateFolderLocation) Then
                    My.Computer.FileSystem.CreateDirectory(MasterTemplateFolderLocation)
                End If

                If Not String.IsNullOrEmpty(My.Settings.MasterTemplateFolderLocation) Then
                    CopyFileMasterTemplate(My.Settings.MasterTemplateFolderLocation, MasterTemplateFolderLocation)
                End If


                My.Settings.MasterTemplateFolderLocation = MasterTemplateFolderLocation
                'Else
                '    My.Settings.MasterTemplateFolderLocation = sDBPath + MasterTemplateDirectoryName
            End If

            'Dim info3 As DirectoryInfo = New DirectoryInfo(My.Settings.MasterTemplateFolderLocation)
            'Dim security3 As DirectorySecurity = info3.GetAccessControl()
            'security3.AddAccessRule(New FileSystemAccessRule("Everyone", FileSystemRights.FullControl, AccessControlType.Allow))
            'info3.SetAccessControl(security3)
            

            If String.IsNullOrEmpty(My.Settings.MasterDGRTemplateFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.MasterDGRTemplateFolderLocation) Then ' OrElse My.Settings.MasterDGRTemplateFolderLocation.Trim <> (sDBPath + MasterDailyTemplateDirectoryName).Trim Then
                Dim MasterDailyTemplateFolderLocation As String = sDBPath + MasterDailyTemplateDirectoryName
                If Not My.Computer.FileSystem.DirectoryExists(MasterDailyTemplateFolderLocation) Then
                    My.Computer.FileSystem.CreateDirectory(MasterDailyTemplateFolderLocation)
                End If

                If Not String.IsNullOrEmpty(My.Settings.MasterDGRTemplateFolderLocation) Then
                    CopyFileMasterTemplate(My.Settings.MasterDGRTemplateFolderLocation, MasterDailyTemplateFolderLocation)
                End If


                My.Settings.MasterDGRTemplateFolderLocation = MasterDailyTemplateFolderLocation
                'Else
                '    My.Settings.MasterDGRTemplateFolderLocation = sDBPath + MasterDailyTemplateDirectoryName
            End If

            'Dim info4 As DirectoryInfo = New DirectoryInfo(My.Settings.MasterDGRTemplateFolderLocation)
            'Dim security4 As DirectorySecurity = info4.GetAccessControl()
            'security4.AddAccessRule(New FileSystemAccessRule("Everyone", FileSystemRights.FullControl, AccessControlType.Allow))
            'info4.SetAccessControl(security4)
            

            'YFC 20220908 Add For Default Template Source From RWEB Application 
            If String.IsNullOrEmpty(My.Settings.DefaultTemplatesFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.DefaultTemplatesFolderLocation) Then ' OrElse My.Settings.DefaultTemplatesFolderLocation.Trim <> (sDBPath + DefaultTemplateDirectoryName).Trim Then
                Dim DefaultTemplateFolderLocation As String = sDBPath + DefaultTemplateDirectoryName
                If Not My.Computer.FileSystem.DirectoryExists(DefaultTemplateFolderLocation) Then
                    My.Computer.FileSystem.CreateDirectory(DefaultTemplateFolderLocation)
                End If

                If Not String.IsNullOrEmpty(My.Settings.DefaultTemplatesFolderLocation) Then
                    CopyFileMasterTemplate(My.Settings.DefaultTemplatesFolderLocation, DefaultTemplateFolderLocation)
                End If


                My.Settings.DefaultTemplatesFolderLocation = DefaultTemplateFolderLocation
                'Else
                '    My.Settings.DefaultTemplatesFolderLocation = sDBPath + DefaultTemplateDirectoryName
            End If

            'Dim info5 As DirectoryInfo = New DirectoryInfo(My.Settings.DefaultTemplatesFolderLocation)
            'Dim security5 As DirectorySecurity = info5.GetAccessControl()
            'security5.AddAccessRule(New FileSystemAccessRule("Everyone", FileSystemRights.FullControl, AccessControlType.Allow))
            'info5.SetAccessControl(security5)
            '===========================================================================================

            'If String.IsNullOrEmpty(My.Settings.DailyTemplatesFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.DailyTemplatesFolderLocation) Then
            '    Dim DailyTemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + DailyTemplateDirectoryName
            '    If Not My.Computer.FileSystem.DirectoryExists(DailyTemplateFolderLocation) Then
            '        My.Computer.FileSystem.CreateDirectory(DailyTemplateFolderLocation)
            '    End If
            '    My.Settings.DailyTemplatesFolderLocation = DailyTemplateFolderLocation
            'End If

            'If String.IsNullOrEmpty(My.Settings.MasterTemplateFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.MasterTemplateFolderLocation) Then
            '    Dim MasterTemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + MasterTemplateDirectoryName
            '    If Not My.Computer.FileSystem.DirectoryExists(MasterTemplateFolderLocation) Then
            '        My.Computer.FileSystem.CreateDirectory(MasterTemplateFolderLocation)
            '    End If
            '    My.Settings.MasterTemplateFolderLocation = MasterTemplateFolderLocation

            'End If

            'If String.IsNullOrEmpty(My.Settings.MasterDGRTemplateFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.MasterDGRTemplateFolderLocation) Then
            '    Dim MasterDailyTemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + MasterDailyTemplateDirectoryName
            '    If Not My.Computer.FileSystem.DirectoryExists(MasterDailyTemplateFolderLocation) Then
            '        My.Computer.FileSystem.CreateDirectory(MasterDailyTemplateFolderLocation)
            '    End If
            '    My.Settings.MasterDGRTemplateFolderLocation = MasterDailyTemplateFolderLocation
            'End If

            ''YFC 20220908 Add For Default Template Source From RWEB Application 
            'If String.IsNullOrEmpty(My.Settings.DefaultTemplatesFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.DefaultTemplatesFolderLocation) Then
            '    Dim DefaultTemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + DefaultTemplateDirectoryName
            '    If Not My.Computer.FileSystem.DirectoryExists(DefaultTemplateFolderLocation) Then
            '        My.Computer.FileSystem.CreateDirectory(DefaultTemplateFolderLocation)
            '    End If
            '    My.Settings.DefaultTemplatesFolderLocation = DefaultTemplateFolderLocation
            'End If



            My.Settings.Save()

            Return True
        Catch ex As Exception
            Return False
        End Try



        Return False
    End Function

    Public Shared Sub GetSavePathReportingConfig(ByVal pPathConfig As String, ByVal pPathReport As String, ByVal pTypeReport As String)
        'Dim reportingFilePath As String = ""
        'reportingFilePath = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), FileHandler.RWeb6SettingFolderName, FileHandler.ReportingSettingFileName)
        'ReportingConfigurationTransaction.Current.Load(reportingFilePath)

        'Dim OldFile As String = pPathConfig + ".old"
        'If (System.IO.File.Exists(OldFile)) Then
        '    System.IO.File.Delete(OldFile)
        'End If

        'System.IO.File.Copy(pPathConfig, OldFile)
        'System.IO.File.Delete(pPathConfig)

        ReportingConfigurationTransaction.Current.Load(pPathConfig)
        My.Settings.TemplatesFolderLocation = pPathReport + pTypeReport
        My.Settings.Save()

        Dim appSetting = ReportingConfigurationTransaction.Current.ReportingSection
        appSetting.Setting.WellReportPath = My.Settings.TemplatesFolderLocation
        ReportingConfigurationTransaction.Current.Save()
    End Sub

    'Public Function SetupTemplateDirectories() As Boolean
    '    Try

    '        If String.IsNullOrEmpty(My.Settings.TemplatesFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.TemplatesFolderLocation) Then
    '            Dim TemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + TemplateDirectoryName
    '            If Not My.Computer.FileSystem.DirectoryExists(TemplateFolderLocation) Then
    '                My.Computer.FileSystem.CreateDirectory(TemplateFolderLocation)
    '            End If
    '            My.Settings.TemplatesFolderLocation = TemplateFolderLocation
    '        End If


    '        If String.IsNullOrEmpty(My.Settings.DailyTemplatesFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.DailyTemplatesFolderLocation) Then
    '            Dim DailyTemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + DailyTemplateDirectoryName
    '            If Not My.Computer.FileSystem.DirectoryExists(DailyTemplateFolderLocation) Then
    '                My.Computer.FileSystem.CreateDirectory(DailyTemplateFolderLocation)
    '            End If
    '            My.Settings.DailyTemplatesFolderLocation = DailyTemplateFolderLocation
    '        End If

    '        If String.IsNullOrEmpty(My.Settings.MasterTemplateFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.MasterTemplateFolderLocation) Then
    '            Dim MasterTemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + MasterTemplateDirectoryName
    '            If Not My.Computer.FileSystem.DirectoryExists(MasterTemplateFolderLocation) Then
    '                My.Computer.FileSystem.CreateDirectory(MasterTemplateFolderLocation)
    '            End If
    '            My.Settings.MasterTemplateFolderLocation = MasterTemplateFolderLocation

    '        End If

    '        If String.IsNullOrEmpty(My.Settings.MasterDGRTemplateFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.MasterDGRTemplateFolderLocation) Then
    '            Dim MasterDailyTemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + MasterDailyTemplateDirectoryName
    '            If Not My.Computer.FileSystem.DirectoryExists(MasterDailyTemplateFolderLocation) Then
    '                My.Computer.FileSystem.CreateDirectory(MasterDailyTemplateFolderLocation)
    '            End If
    '            My.Settings.MasterDGRTemplateFolderLocation = MasterDailyTemplateFolderLocation
    '        End If

    '        'YFC 20220908 Add For Default Template Source From RWEB Application 
    '        If String.IsNullOrEmpty(My.Settings.DefaultTemplatesFolderLocation) OrElse Not My.Computer.FileSystem.DirectoryExists(My.Settings.DefaultTemplatesFolderLocation) Then
    '            Dim DefaultTemplateFolderLocation As String = My.Settings.TemplateRootDirectory + "\" + DefaultTemplateDirectoryName
    '            If Not My.Computer.FileSystem.DirectoryExists(DefaultTemplateFolderLocation) Then
    '                My.Computer.FileSystem.CreateDirectory(DefaultTemplateFolderLocation)
    '            End If
    '            My.Settings.DefaultTemplatesFolderLocation = DefaultTemplateFolderLocation
    '        End If



    '        My.Settings.Save()

    '        Return True
    '    Catch ex As Exception
    '        Return False
    '    End Try



    '    Return False
    'End Function

    'Public Function SetMasterTemplateFolderLocation() As Boolean
    '    Dim fb As New FolderBrowserDialog
    '    'Dim dirName As String = "\MasterReportingTemplate"
    '    Dim dirName As String = "\" + MasterTemplateDirectoryName
    '    fb.Reset()
    '    fb.Description = "Select the R-Web Data Directory   ...\RWEB_SQL\Data"
    '    fb.ShowNewFolderButton = True
    '    If fb.ShowDialog = Forms.DialogResult.OK Then
    '        My.Settings.MasterTemplateFolderLocation = fb.SelectedPath



    '        If Not My.Computer.FileSystem.DirectoryExists(My.Settings.MasterTemplateFolderLocation + dirName) Then
    '            My.Computer.FileSystem.CreateDirectory(My.Settings.MasterTemplateFolderLocation + dirName)
    '        End If

    '        My.Settings.MasterTemplateFolderLocation = My.Settings.MasterTemplateFolderLocation + dirName
    '        My.Settings.Save()

    '        Return True

    '    End If
    '    Return False
    'End Function

    'YFC 20130113
    Public Function SetMasterTemplateFolderLocation(Optional ByRef dirName As String = "") As String
        Dim fb As New FolderBrowserDialog
        'Dim dirName As String = "\MasterReportingTemplate"
        dirName = "\" + MasterTemplateDirectoryName
        fb.Reset()
        fb.Description = "Select the R-Web Data Directory   ...\RWEB_SQL\Data"
        fb.ShowNewFolderButton = True
        If fb.ShowDialog = Forms.DialogResult.OK Then
            Return fb.SelectedPath

        End If

        Return String.Empty
    End Function

    Public Sub SetSaveMasterTemplateFolderLocation(ByRef appFolder As String)
        'Dim dirName As String = "\" + MasterTemplateDirectoryName

        My.Settings.MasterTemplateFolderLocation = appFolder

        If Not My.Computer.FileSystem.DirectoryExists(My.Settings.MasterTemplateFolderLocation) Then
            My.Computer.FileSystem.CreateDirectory(My.Settings.MasterTemplateFolderLocation)
        End If

        My.Settings.MasterTemplateFolderLocation = My.Settings.MasterTemplateFolderLocation
        My.Settings.Save()
    End Sub
    '-------------------------------------------------------------------

    'Public Function SetMasterDailyTemplateFolderLocation() As Boolean
    '    Dim fb As New FolderBrowserDialog


    '    'Dim dirName As String = "\MasterDailyReportingTemplate"
    '    Dim dirName As String = "\" + MasterDailyTemplateDirectoryName
    '    fb.Reset()
    '    fb.Description = "Select the R-Web Data Directory   ...\RWEB_SQL\Data"
    '    fb.ShowNewFolderButton = True
    '    If fb.ShowDialog = Forms.DialogResult.OK Then
    '        My.Settings.MasterDGRTemplateFolderLocation = fb.SelectedPath

    '        If Not My.Computer.FileSystem.DirectoryExists(My.Settings.MasterDGRTemplateFolderLocation + dirName) Then
    '            My.Computer.FileSystem.CreateDirectory(My.Settings.MasterDGRTemplateFolderLocation + dirName)
    '        End If

    '        My.Settings.MasterDGRTemplateFolderLocation = My.Settings.MasterDGRTemplateFolderLocation + dirName
    '        My.Settings.Save()

    '        Return True

    '    End If
    '    Return False
    'End Function

    'YFC 20130113
    Public Function SetMasterDailyTemplateFolderLocation(Optional ByRef dirName As String = "") As String
        Dim fb As New FolderBrowserDialog
        'Dim dirName As String = "\MasterDailyReportingTemplate"
        dirName = "\" + MasterDailyTemplateDirectoryName
        fb.Reset()
        fb.Description = "Select the R-Web Data Directory   ...\RWEB_SQL\Data"
        fb.ShowNewFolderButton = True
        If fb.ShowDialog = Forms.DialogResult.OK Then
            Return fb.SelectedPath

        End If

        Return String.Empty
    End Function

    Public Sub SetSaveMasterDailyTemplateFolderLocation(ByRef appFolder As String)
        'Dim dirName As String = "\" + MasterDailyTemplateDirectoryName

        My.Settings.MasterDGRTemplateFolderLocation = appFolder
       
        If Not My.Computer.FileSystem.DirectoryExists(My.Settings.MasterDGRTemplateFolderLocation) Then
            My.Computer.FileSystem.CreateDirectory(My.Settings.MasterDGRTemplateFolderLocation)
        End If

        My.Settings.MasterDGRTemplateFolderLocation = My.Settings.MasterDGRTemplateFolderLocation
        My.Settings.Save()
    End Sub
    '-------------------------------------------------------------------------

    'Public Function SetTemplateFolderLocation() As Boolean
    '    Dim fb As New FolderBrowserDialog
    '    Dim dirName As String = "\" + TemplateDirectoryName
    '    fb.Reset()
    '    fb.Description = "Select a directory "
    '    fb.ShowNewFolderButton = True
    '    If fb.ShowDialog = Forms.DialogResult.OK Then
    '        My.Settings.TemplatesFolderLocation = fb.SelectedPath

    '        If Not My.Computer.FileSystem.DirectoryExists(My.Settings.TemplatesFolderLocation + dirName) Then
    '            My.Computer.FileSystem.CreateDirectory(My.Settings.TemplatesFolderLocation + dirName)
    '        End If

    '        My.Settings.TemplatesFolderLocation = My.Settings.TemplatesFolderLocation + dirName
    '        My.Settings.Save()

    '        Return True

    '    End If
    '    Return False
    'End Function

    'YFC 20130113
    Public Function SetTemplateFolderLocation(Optional ByRef dirName As String = "") As String
        Dim fb As New FolderBrowserDialog
        dirName = "\" + TemplateDirectoryName
        fb.Reset()
        fb.Description = "Select a directory "
        fb.ShowNewFolderButton = True
        If fb.ShowDialog = Forms.DialogResult.OK Then
            Return fb.SelectedPath

        End If

        Return String.Empty
    End Function

    Public Sub SetSaveTemplateFolderLocation(ByRef appFolder As String)
        'Dim dirName As String = "\" + TemplateDirectoryName

        My.Settings.TemplatesFolderLocation = appFolder

        If Not My.Computer.FileSystem.DirectoryExists(My.Settings.TemplatesFolderLocation) Then
            My.Computer.FileSystem.CreateDirectory(My.Settings.TemplatesFolderLocation)
        End If

        My.Settings.TemplatesFolderLocation = My.Settings.TemplatesFolderLocation
        My.Settings.Save()
    End Sub
    '--------------------------------------------------------------------------




    'YFC 20220908 Add For Default Template Source From RWEB Application 
    Public Function SetDefaultTemplateFolderLocation(Optional ByRef dirName As String = "") As String
        Dim fb As New FolderBrowserDialog
        dirName = "\" + DefaultTemplateDirectoryName
        fb.Reset()
        fb.Description = "Select a directory "
        fb.ShowNewFolderButton = True
        If fb.ShowDialog = Forms.DialogResult.OK Then
            Return fb.SelectedPath

        End If

        Return String.Empty
    End Function

    Public Sub SetSaveDefaultTemplateFolderLocation(ByRef appFolder As String)
        My.Settings.DefaultTemplatesFolderLocation = appFolder

        If Not My.Computer.FileSystem.DirectoryExists(My.Settings.DefaultTemplatesFolderLocation) Then
            My.Computer.FileSystem.CreateDirectory(My.Settings.DefaultTemplatesFolderLocation)
        End If

        My.Settings.DefaultTemplatesFolderLocation = My.Settings.DefaultTemplatesFolderLocation
        My.Settings.Save()
    End Sub
    '--------------------------------------------------------------------------



    Public Sub SetCustomColors(ByVal customCols() As Integer)
        My.Settings.CustomColors = New System.Collections.Specialized.StringCollection
        For i = 0 To customCols.Count - 1
            My.Settings.CustomColors.Add(customCols(i).ToString())
        Next
        My.Settings.Save()
    End Sub

    Public Function GetCustomColors() As List(Of Integer)
        Dim colList As New List(Of Integer)
        If Not My.Settings.CustomColors Is Nothing Then
            For Each c As String In My.Settings.CustomColors
                colList.Add(CInt(c))
            Next
        End If
        Return colList
    End Function

    'Public Function SetDailyReportFolderLocation() As Boolean
    '    Dim fb As New FolderBrowserDialog
    '    Dim dirName As String = "\" + DailyTemplateDirectoryName
    '    fb.Reset()
    '    fb.Description = "Select a directory "
    '    fb.ShowNewFolderButton = True
    '    If fb.ShowDialog = Forms.DialogResult.OK Then
    '        My.Settings.DailyTemplatesFolderLocation = fb.SelectedPath

    '        If Not My.Computer.FileSystem.DirectoryExists(My.Settings.DailyTemplatesFolderLocation + dirName) Then
    '            My.Computer.FileSystem.CreateDirectory(My.Settings.DailyTemplatesFolderLocation + dirName)
    '        End If

    '        My.Settings.DailyTemplatesFolderLocation = My.Settings.DailyTemplatesFolderLocation + dirName
    '        My.Settings.Save()

    '        Return True

    '    End If
    '    Return False
    'End Function

    'YFC 20130113
    Public Function SetDailyReportFolderLocation(Optional ByRef dirName As String = "") As String
        Dim fb As New FolderBrowserDialog
        dirName = "\" + DailyTemplateDirectoryName
        fb.Reset()
        fb.Description = "Select a directory "
        fb.ShowNewFolderButton = True
        If fb.ShowDialog = Forms.DialogResult.OK Then
            Return fb.SelectedPath

        End If

        Return String.Empty
    End Function

    Public Sub SetSaveDailyReportFolderLocation(ByRef appFolder As String)
        'Dim dirName As String = "\" + DailyTemplateDirectoryName

        My.Settings.DailyTemplatesFolderLocation = appFolder

        If Not My.Computer.FileSystem.DirectoryExists(My.Settings.DailyTemplatesFolderLocation) Then
            My.Computer.FileSystem.CreateDirectory(My.Settings.DailyTemplatesFolderLocation)
        End If

        My.Settings.DailyTemplatesFolderLocation = My.Settings.DailyTemplatesFolderLocation
        My.Settings.Save()
    End Sub
    '--------------------------------------------------------------

    Public Function SetUserFileList(ByVal fileName As String) As List(Of State.UserFile)
        Try
            Dim uList As String = My.Settings.UserFiles
            Dim u As State.UserFiles
            If Not String.IsNullOrEmpty(uList) Then
                u = DirectCast(State.StateHelper.DeSerialize(uList, GetType(State.UserFiles)), State.UserFiles)
            Else
                u = New State.UserFiles
            End If
            If Not String.IsNullOrEmpty(fileName) Then
                u.AddFile(fileName)
            End If

            My.Settings.UserFiles = State.StateHelper.Serialize(u)
            My.Settings.Save()
            Return u.UserFiles
        Catch ex As Exception
            'Logger.Log(ex)

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Function


    Public Sub ClearRecentItemsList()
        Dim uList As String = My.Settings.UserFiles
        Dim u As State.UserFiles
        If Not String.IsNullOrEmpty(uList) Then
            u = DirectCast(State.StateHelper.DeSerialize(uList, GetType(State.UserFiles)), State.UserFiles)
        Else
            u = New State.UserFiles
        End If
        u.UserFiles = New List(Of State.UserFile)

        My.Settings.UserFiles = State.StateHelper.Serialize(u)
        My.Settings.Save()
    End Sub

    

End Class
