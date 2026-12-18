Option Strict Off

Imports System.Data.SqlClient
Imports System.Data
Imports Microsoft.VisualBasic




Class Application



    ' Application-level events, such as Startup, Exit, and DispatcherUnhandledException
    ' can be handled in this file.

    Private _dataBaseVersion As String

    Public Property DataBaseVersion() As String
        Get
            Return _dataBaseVersion
        End Get
        Set(ByVal value As String)
            _dataBaseVersion = value
        End Set
    End Property

    Private _progressBarReporting As ProgressBarReportingRWEB5
    Public Property ProgressBarReporting() As ProgressBarReportingRWEB5
        Get
            Return _progressBarReporting
        End Get
        Set(value As ProgressBarReportingRWEB5)
            _progressBarReporting = value
        End Set
    End Property

    Private _progressBarReportingWPF As ProgressBarWPF
    Public Property ProgressBarReportingWPF() As ProgressBarWPF
        Get
            Return _progressBarReportingWPF
        End Get
        Set(value As ProgressBarWPF)
            _progressBarReportingWPF = value
        End Set
    End Property



    Private Sub Application_UnhandledException(ByVal sender As Object, ByVal args As UnhandledExceptionEventArgs)
        Dim e As Exception = DirectCast(args.ExceptionObject, Exception)

        'MessageBox.Show("Error 1:  " & e.ToString() & ", Error 2: " & e.Message.ToString())
        'If Not e.Message.Contains("Window must be shown before extending glass") Then
        If (e.InnerException IsNot Nothing) Then
            MsgBox(e.Message & vbNewLine & e.InnerException.Message, MsgBoxStyle.Exclamation, "Application Error")  'ARS-20121008
            Resume Next
        Else
            MsgBox(e.Message, MsgBoxStyle.Exclamation, "Application Error")
            Resume Next
        End If
        
        'RWebReportingWindow.MessageLogger(e)
        'End If


    End Sub

    Private Sub Application_DispatcherUnhandledException(sender As Object, e As System.Windows.Threading.DispatcherUnhandledExceptionEventArgs) Handles Me.DispatcherUnhandledException
        'MessageBox.Show("Application_DispatcherUnhandledException: " + e.Exception.Message)
        'Dim er As Exception = DirectCast(e.Exception, Exception)
        e.Handled = True
    End Sub

    'Private Sub Application_Exit(ByVal sender As Object, ByVal e As System.Windows.ExitEventArgs) Handles Me.Exit
    '    MessageBox.Show("Exit")
    '    Shutdown()
    'End Sub

    Public Function IsProcessRunning(ByVal sProcess As String) As Boolean
        IsProcessRunning = IsProcessRunningWMI(sProcess)
    End Function

    'Public Function IsProcessRunning() As Boolean
    '    IsProcessRunning = IsProcessRunningWMI()
    'End Function

    Private Function IsProcessRunningWMI(ByVal sProcess As String) As Boolean
        'check running process using WMI: get all running process and check if requested process is running

        Dim isExist As Boolean
        isExist = False

        'get all running process
        Dim Process As Object
        For Each Process In Interaction.GetObject("winmgmts:").ExecQuery("Select * from Win32_Process")
            Debug.Print(Process.Caption)
            If UCase(Process.Caption) = UCase(sProcess) Then isExist = True
        Next

        IsProcessRunningWMI = isExist

    End Function

    'Private Function IsProcessRunningWMI() As Boolean
    '    'check running process using WMI: get all running process and check if requested process is running

    '    Dim isExist As Boolean
    '    isExist = False

    '    Dim prosesName As String = Process.GetCurrentProcess().ProcessName
    '    Dim split As String() = prosesName.Split(".")


    '    Dim localByName As Process() = Process.GetProcessesByName(split(0).ToString.Trim())
    '    If localByName IsNot Nothing Then
    '        isExist = True
    '    End If

    '    IsProcessRunningWMI = isExist

    'End Function


    Private Sub Application_Startup(ByVal sender As Object, ByVal e As System.Windows.StartupEventArgs) Handles Me.Startup
        Dim parms As String() = e.Args.ToArray

        Dim pageWidthReporting As Integer = CInt(SystemParameters.FullPrimaryScreenWidth * 0.5)
        Dim pageHeightReporting As Integer = CInt(SystemParameters.FullPrimaryScreenHeight * 0.25)

        AddHandler AppDomain.CurrentDomain.UnhandledException, AddressOf Application_UnhandledException

        Me.ShutdownMode = ShutdownMode.OnExplicitShutdown

        If expired() Then
            Shutdown()
        End If

        'If IsProcessRunning("RWebReporting.exe") Then
        '    MsgBox("Reporting module is already loaded.", vbOKOnly + vbExclamation)
        '    Exit Sub
        'End If

        My.Settings.LastWellID = String.Empty
        My.Settings.LastHoleID = String.Empty

        'Add YFC 20120721
        My.Settings.LastDGRDate = String.Empty


        My.Settings.LastDGRDateKey = String.Empty 'YFC 20130107

        My.Settings.LastQueryLessonLearned = String.Empty 'YFC 20130522

        My.Settings.CategoryTemplate = String.Empty 'YFC 20150311

        My.Settings.GeominType = String.Empty

        'My.Settings.LastReportVersion = String.Empty 'YFC 20130522


        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEBMARK UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e CategoryTemplate=Geomin GeominType=Report PathFile="

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEBMARK UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e CoreID=39f6c99e-413f-4219-9f26-6b8217e13c1e DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEBMARK UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 CoreID=4bb66682-f0db-4817-ae6f-d4ce8504a9b1 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id"  'HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 CoreID=b1909bb7-dea2-407b-8aeb-5a1da6d192b8 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id" '"DataSource=AZLAN-PC\SQL2019 Database=RWEBMARK UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=5c989f99-cc55-424a-a903-f0b3f9d122a3 WellID=aa5cdaef-72df-4a4e-aea1-49913981593f CoreID=3dfcd372-9f16-46e6-9e4b-68266d501a13 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 UserSet=1 DefaultReport=Default_Formation_Tops_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=FormationTops LastUomFromRWeb5=ImperialUnits_Id"  'HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 CoreID=b1909bb7-dea2-407b-8aeb-5a1da6d192b8 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id" '"DataSource=AZLAN-PC\SQL2019 Database=RWEBMARK UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=5c989f99-cc55-424a-a903-f0b3f9d122a3 WellID=aa5cdaef-72df-4a4e-aea1-49913981593f CoreID=3dfcd372-9f16-46e6-9e4b-68266d501a13 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DefaultReport=Default_Cuttings_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Cuttings LastUomFromRWeb5=ImperialUnits_Id"  'HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 CoreID=b1909bb7-dea2-407b-8aeb-5a1da6d192b8 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id" '"DataSource=AZLAN-PC\SQL2019 Database=RWEBMARK UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=5c989f99-cc55-424a-a903-f0b3f9d122a3 WellID=aa5cdaef-72df-4a4e-aea1-49913981593f CoreID=3dfcd372-9f16-46e6-9e4b-68266d501a13 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DefaultReport=Default_Cuttings_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Cuttings LastUomFromRWeb5=ImperialUnits_Id IntervalFrom=411.47 IntervalTo=1066.554"  'HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 CoreID=b1909bb7-dea2-407b-8aeb-5a1da6d192b8 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id" '"DataSource=AZLAN-PC\SQL2019 Database=RWEBMARK UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=5c989f99-cc55-424a-a903-f0b3f9d122a3 WellID=aa5cdaef-72df-4a4e-aea1-49913981593f CoreID=3dfcd372-9f16-46e6-9e4b-68266d501a13 DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=Coring LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 RunId=3f9505d0-c965-46b5-a285-ac2cc00baaf9 DefaultReport=Default_Sidewall_Core_Shot_Summary_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=SWCShots LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 RunId=77df7770-63fa-4dc3-90aa-6d5a3cb744ff DefaultReport=Default_Sidewall_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=SWCDescription LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e RunId=8d0107da-527f-4cc3-b8d8-cce816b21979 DefaultReport=RSWC_Test_Parameter.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=RotaryShots LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e RunId=fec905e4-ccce-49a2-ac17-18925094b9be DefaultReport=Default_Rotary_Core_Description_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=RotaryDescription LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DefaultReport=Default_Operations_Summary_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=DailyOperationSummary LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DefaultReport=Default_Well_Diary_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=WellDiary LastUomFromRWeb5=ImperialUnits_Id"


        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 SuiteId=be7195b0-e4d6-496e-8aec-5532c119d04b DefaultReport=Default_Wireline_Observer_Log_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=WirelineObserverLog LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 RunToolId=e935d480-c0a0-457e-b2a7-44c107ff613b DefaultReport=Default_MWD_FEWD_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=MWDFEWD LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e PrimaryId=b72b71c9-9651-406f-afd2-64c83fb1303a MainId=959218fc-8c85-4b6c-9f74-791b7e74cddd MinorId=01cd67a7-b7f6-49a2-bba5-0542a989ebc0 DefaultReport=Default_Lessons_Learned_by_Category.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=LessonsLearnedCategory LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e HoleIdMulti=a58c7ea7-bf1b-4e2d-a666-9703ad841a60|e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 DefaultReport=Default_Lessons_Learned_by_Category.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=LessonsLearnedCategory LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e HoleIdMulti=a58c7ea7-bf1b-4e2d-a666-9703ad841a60|e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 DefaultReport=Default_Lessons_Learned_By_Formation.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=LessonsLearnedFormation LastUomFromRWeb5=ImperialUnits_Id"


        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e PrimaryId=7da38165-a3f5-4641-adc5-48180a37c466 MainId=03df09f6-ed31-4483-b5be-b9cfe9571b9e MinorId=f4c87ed3-5f5b-4b39-b785-5002975097eb DefaultReport=Default_Lessons_Learned_By_Formation.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=LessonsLearnedFormation LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DefaultReport=Default_Linked_Doc_By_Category.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=LinkedDocCategory LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DefaultReport=Default_Linked_Doc_by_Selected_Wells.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=LinkedDocSelectedWells LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 SuiteId=be7195b0-e4d6-496e-8aec-5532c119d04b DefaultReport=Default_Wireline_Logging_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=LoggingReport LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e SuiteId=e8b37838-d590-4327-9b97-2dc24ed8b3ff RunId=77df7770-63fa-4dc3-90aa-6d5a3cb744ff DefaultReport=Default_Wireline_Pressure_Data_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=PressureReport LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e RunId=8d0107da-527f-4cc3-b8d8-cce816b21979 DefaultReport=Default_Wireline_Sampling_Record_Detailed_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=SamplingReportDetail LastUomFromRWeb5=ImperialUnits_Id"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e SuiteId=8d0107da-527f-4cc3-b8d8-cce816b21979 DefaultReport=Default_Wireline_Sampling_Record_Summary_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=SamplingReportSummary LastUomFromRWeb5=ImperialUnits_Id"


        'Dim str As String = "IDAY-FC\SQLEXPRESS RWEB_CLOUD_NEW sa P@ssw0rd Administrator e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 df544716-35a2-4062-97de-bac31d115555"
        'Dim str As String = "IDAY-FC\SQLEXPRESS RWEB_CLOUD_NEW sa P@ssw0rd Operations E840E0BD-0FEA-4ED9-81E5-89020D898F54 A6A6ECF4-D768-41C6-A131-D5A305787A5F"
        Dim str As String = "IDAY-FC\SQLEXPRESS RWEB_CLOUD_NEW sa P@ssw0rd Operations DA27A8EB-B8B6-44D6-B772-965500B49D1B A6A6ECF4-D768-41C6-A131-D5A305787A5F"



        'Dim str As String = "DataSource=RWEBDEV-XP\RWEB Database=RWEBTEST UserID=RWEB_Login Password=power UserLogin=Operations HoleID={E6CB7A83-5AA3-4AB4-81FF-DB76DE49AA38} WellID={DF544716-35A2-4062-97DE-BAC31D115555} CoreID={4BB66682-F0DB-4817-AE6F-D4CE8504A9B1} DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 AutomaticPreview=Y"

        'Dim str As String = "DataSource=RWEBDEV-XP\RWEB Database=RWEBTEST UserID=RWEB_Login Password=power UserLogin=Operations HoleID={E6CB7A83-5AA3-4AB4-81FF-DB76DE49AA38} WellID={DF544716-35A2-4062-97DE-BAC31D115555} CoreID={4BB66682-F0DB-4817-AE6F-D4CE8504A9B1} DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB5 AutomaticPreview=Y"


        'Dim str As String = "AZLAN-PC\\SQL2019 RWEB515 sa P@ssw0rd Operations 4180f773-40a1-4b79-b57b-ce35b9d52ddb 14494380-5831-413c-a4cc-e0618f46d999"

        'Dim ' As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEBMARK UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=A58C7EA7-BF1B-4E2D-A666-9703AD841A60 WellID=E31D8F12-0A64-4E75-9EA1-8A7A801BAF3E CoreID=39F6C99E-413F-4219-9F26-6B8217E13C1E DefaultReport=Default_Core_Description_Report.rwx CategoryTemplate=RWEB6"

        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DefaultReport=Default_Well_Sketch.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=WellSketch LastUomFromRWeb5=ImperialUnits_Id"
        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 PlatformId=991fe669-8ef4-4335-a588-f409f5bc4cff DefaultReport=Default_Platform_Slot_Location_Detail.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=PlatformSlot LastUomFromRWeb5=ImperialUnits_Id"
        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60 WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e SurveyId=ad1edc37-4033-45c2-b035-89195f610284 DefaultReport=Default_Survey_Report.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=SurveyReport LastUomFromRWeb5=ImperialUnits_Id"
        'Dim str As String = "DataSource=AZLAN-PC\SQL2019 Database=RWEB515 UserID=sa Password=P@ssw0rd UserLogin=Operations HoleID=e6cb7a83-5aa3-4ab4-81ff-db76de49aa38 WellID=df544716-35a2-4062-97de-bac31d115555 DGRId=9e30e6b0-4d39-4eb0-b728-22531fb88406 DefaultReport=Default_DGR.rwx CategoryTemplate=RWEB5 SourceDefaultTemplate=DGRReport LastUomFromRWeb5=ImperialUnits_Id"


        'Dim parms As String() = e.Args.ToArray
        'Dim parms As String() = str.Split(New Char() {" "c})

        'MessageBox.Show(parms(0).ToString + "-" + parms(1).ToString + "-" + parms(2).ToString + "-" + parms(3).ToString + "-" + parms(4).ToString + "-" + parms(5).ToString + "-" + parms(6).ToString)

        'MessageBox.Show(parms.Length.ToString())

        If parms.Length = 7 Then
            '===========================================================
            'Encript Connection String 
            '===========================================================
            Dim cripto As New TextUtility.Cryptograph
            Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", parms(0), parms(1), parms(2), parms(3))
            Dim dbConnStringCripto As String = cripto.Encrypt(dbConnString)


            'Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", "ACER-PC\SQL_2008", "CONDB", "sa", "P@ssw0rd")

            My.Settings.CommandLineStart = True

            My.Settings.LastConnectionStringUsed = dbConnStringCripto
            '===========================================================

            'My.Settings.LastConnectionStringUsed = dbConnString
            'My.Settings.LastUserName = "Operations" 'userLogin(1)
            'My.Settings.LastHoleID = "E6CB7A83-5AA3-4AB4-81FF-DB76DE49AA38" 'holeID(1)
            'My.Settings.LastWellID = "DF544716-35A2-4062-97DE-BAC31D115555" 'wellID(1)

            'My.Settings.TemplatesFolderLocation = Nothing
            'My.Settings.MasterTemplateFolderLocation = Nothing
            'My.Settings.MasterDGRTemplateFolderLocation = Nothing
            'My.Settings.DailyTemplatesFolderLocation = Nothing
            'My.Settings.DefaultTemplatesFolderLocation = Nothing
            'My.Settings.TemplateRootDirectory = Nothing

            My.Settings.LastUserName = parms(4)
            My.Settings.LastWellID = parms(5)
            My.Settings.LastHoleID = parms(6)
            My.Settings.LastIntervalCuttingsFrom = Nothing
            My.Settings.LastIntervalCuttingsTo = Nothing
            My.Settings.LastSuiteNo = Nothing
            My.Settings.LastRunNo = Nothing
            My.Settings.LastHoleIdMulti = Nothing
            My.Settings.LastPlatformNo = Nothing
            My.Settings.LastSurveyNo = Nothing
            My.Settings.LastDGRNo = Nothing

            ''Add YFC 20120721
            'My.Settings.LastDGRDate = parms(18)

            'MessageBox.Show(categoryTemplate(1) + "  " + geominType(1))

            'command line params
            '"Data Source=AC-WKS-DEV-04\SQLEXPRESS;Initial Catalog=RWEB;User ID=rweb_login;Password=*****" "Operations" "4180f773-40a1-4b79-b57b-ce35b9d52ddb" "14494380-5831-413c-a4cc-e0618f46d999"

            '  "AC-WKS-DEV-04\SQLEXPRESS" "RWEB" "rweb_login" "power" "Operations" "4180f773-40a1-4b79-b57b-ce35b9d52ddb" "14494380-5831-413c-a4cc-e0618f46d999"

        ElseIf parms.Length = 10 Then
            '===========================================================
            'Encript Connection String 
            '===========================================================
            Dim cripto As New TextUtility.Cryptograph
            '===========================================================

            Dim dataSource As String() = parms(0).Split(New Char() {"="c})
            Dim database As String() = parms(1).Split(New Char() {"="c})
            Dim userID As String() = parms(2).Split(New Char() {"="c})
            Dim password As String() = parms(3).Split(New Char() {"="c})
            Dim userLogin As String() = parms(4).Split(New Char() {"="c})
            Dim holeID As String() = parms(5).Split(New Char() {"="c})
            Dim wellID As String() = parms(6).Split(New Char() {"="c})
            Dim categoryTemplate As String() = parms(7).Split(New Char() {"="c})
            Dim geominType As String() = parms(8).Split(New Char() {"="c})
            Dim pathFileReport As String() = parms(9).Split(New Char() {"="c})


            Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", dataSource(1), database(1), userID(1), password(1))

            '===========================================================
            'Encript Connection String 
            '===========================================================
            Dim dbConnStringCripto As String = cripto.Encrypt(dbConnString)
            '===========================================================


            My.Settings.CommandLineStart = True
            'My.Settings.LastConnectionStringUsed = dbConnString

            '===========================================================
            'Encript Connection String 
            '===========================================================
            My.Settings.LastConnectionStringUsed = dbConnStringCripto
            '===========================================================

            My.Settings.LastUserName = userLogin(1)
            My.Settings.LastHoleID = holeID(1)
            My.Settings.LastWellID = wellID(1)
            My.Settings.CategoryTemplate = categoryTemplate(1)
            My.Settings.GeominType = geominType(1)
            My.Settings.PathFileReport = pathFileReport(1)
            My.Settings.LastIntervalCuttingsFrom = Nothing
            My.Settings.LastIntervalCuttingsTo = Nothing
            My.Settings.LastSuiteNo = Nothing
            My.Settings.LastRunNo = Nothing
            My.Settings.LastHoleIdMulti = Nothing
            My.Settings.LastPlatformNo = Nothing
            My.Settings.LastSurveyNo = Nothing
            My.Settings.LastDGRNo = Nothing

        ElseIf parms.Length = 11 Then
            'Untuk Cutting Description, Daily Operation Summary, WellDiary
            '===========================================================
            'Encript Connection String 
            '===========================================================
            Dim cripto As New TextUtility.Cryptograph
            '===========================================================
            Dim sourceDefaultTemplate As String() = parms(9).Split(New Char() {"="c})


            Dim dataSource As String() = parms(0).Split(New Char() {"="c})
            Dim database As String() = parms(1).Split(New Char() {"="c})
            Dim userID As String() = parms(2).Split(New Char() {"="c})
            Dim password As String() = parms(3).Split(New Char() {"="c})
            Dim userLogin As String() = parms(4).Split(New Char() {"="c})
            Dim holeID As String() = parms(5).Split(New Char() {"="c})
            Dim wellID As String() = parms(6).Split(New Char() {"="c})
            Dim report As String() = parms(7).Split(New Char() {"="c})
            Dim category As String() = parms(8).Split(New Char() {"="c})
            Dim uomFromRWeb5 As String() = parms(10).Split(New Char() {"="c})

            'Dim form1 As ProgressBarWPF = New ProgressBarWPF()
            '_progressBarReportingWPF = form1
            '_progressBarReportingWPF.VerticalAlignment = VerticalAlignment.Center
            '_progressBarReportingWPF.HorizontalAlignment = HorizontalAlignment.Center
            '_progressBarReportingWPF.Show()
            '_progressBarReportingWPF.ProgressBar1.Value = 0
            '_progressBarReportingWPF.ProgressBar1.Maximum = 20
            '_progressBarReportingWPF.ProgressBar1.Minimum = 0
            '_progressBarReportingWPF.ProgressBar1.Value = _progressBarReporting.ProgressBar1.Value + 1

            Dim form1 As ProgressBarReportingRWEB5 = New ProgressBarReportingRWEB5()
            _progressBarReporting = form1
            _progressBarReporting.Width = pageWidthReporting
            _progressBarReporting.Height = pageHeightReporting
            _progressBarReporting.StartPosition = Forms.FormStartPosition.CenterScreen
            _progressBarReporting.Show()
            _progressBarReporting.ProgressBar1.Visible = True
            _progressBarReporting.ProgressBar1.Width = _progressBarReporting.Width - 150
            _progressBarReporting.ProgressBar1.Value = 0
            _progressBarReporting.ProgressBar1.Maximum = 20
            _progressBarReporting.ProgressBar1.Minimum = 0
            _progressBarReporting.ProgressBar1.Value = _progressBarReporting.ProgressBar1.Value + 1


            Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", dataSource(1), database(1), userID(1), password(1))
            '===========================================================
            'Encript Connection String 
            '===========================================================
            Dim dbConnStringCripto As String = cripto.Encrypt(dbConnString)
            '===========================================================

            My.Settings.CommandLineStart = True
            'My.Settings.LastConnectionStringUsed = dbConnString
            '===========================================================
            'Encript Connection String 
            '===========================================================
            My.Settings.LastConnectionStringUsed = dbConnStringCripto
            '===========================================================
            My.Settings.LastUserName = userLogin(1)
            My.Settings.LastHoleID = holeID(1)
            My.Settings.LastWellID = wellID(1)
            My.Settings.DefaultReportName = report(1)
            My.Settings.CategoryTemplate = category(1)
            My.Settings.SourceDefaultTemplate = sourceDefaultTemplate(1)
            My.Settings.LastUomFromRWeb5 = uomFromRWeb5(1)
            My.Settings.LastIntervalCuttingsFrom = Nothing
            My.Settings.LastIntervalCuttingsTo = Nothing
            My.Settings.LastSuiteNo = Nothing
            My.Settings.LastRunNo = Nothing
            My.Settings.LastHoleIdMulti = Nothing
            My.Settings.LastPlatformNo = Nothing
            My.Settings.LastSurveyNo = Nothing
            My.Settings.LastDGRNo = Nothing

            _progressBarReporting.ProgressBar1.Value = _progressBarReporting.ProgressBar1.Value + 1

        ElseIf parms.Length = 12 Then
            'Untuk Coring, Formations, Operational Diary 
            '===========================================================
            'Encript Connection String 
            '===========================================================
            Dim cripto As New TextUtility.Cryptograph
            '===========================================================

            Dim sourceDefaultTemplate As String() = parms(10).Split(New Char() {"="c})


            Dim dataSource As String() = parms(0).Split(New Char() {"="c})
            Dim database As String() = parms(1).Split(New Char() {"="c})
            Dim userID As String() = parms(2).Split(New Char() {"="c})
            Dim password As String() = parms(3).Split(New Char() {"="c})
            Dim userLogin As String() = parms(4).Split(New Char() {"="c})
            Dim holeID As String() = parms(5).Split(New Char() {"="c})
            Dim wellID As String() = parms(6).Split(New Char() {"="c})
            'Dim coreID As String() = parms(7).Split(New Char() {"="c})
            Dim param1 As String() = parms(7).Split(New Char() {"="c})
            Dim report As String() = parms(8).Split(New Char() {"="c})
            Dim category As String() = parms(9).Split(New Char() {"="c})
            Dim uomFromRWeb5 As String() = parms(11).Split(New Char() {"="c})

            Dim form1 As ProgressBarReportingRWEB5 = New ProgressBarReportingRWEB5()
            _progressBarReporting = form1

            _progressBarReporting.Width = pageWidthReporting
            _progressBarReporting.Height = pageHeightReporting
            _progressBarReporting.StartPosition = Forms.FormStartPosition.CenterScreen
            _progressBarReporting.Show()
            _progressBarReporting.ProgressBar1.Visible = True
            _progressBarReporting.ProgressBar1.Width = _progressBarReporting.Width - 150
            _progressBarReporting.ProgressBar1.Value = 0
            _progressBarReporting.ProgressBar1.Maximum = 20
            _progressBarReporting.ProgressBar1.Minimum = 0
            _progressBarReporting.ProgressBar1.Value = _progressBarReporting.ProgressBar1.Value + 1

            My.Settings.LastHoleIdMulti = Nothing
            Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", dataSource(1), database(1), userID(1), password(1))
            '===========================================================
            'Encript Connection String 
            '===========================================================
            Dim dbConnStringCripto As String = cripto.Encrypt(dbConnString)
            '===========================================================
            My.Settings.CommandLineStart = True
            'My.Settings.LastConnectionStringUsed = dbConnString
            '===========================================================
            'Encript Connection String 
            '===========================================================
            My.Settings.LastConnectionStringUsed = dbConnStringCripto
            '===========================================================
            My.Settings.LastUserName = userLogin(1)
            My.Settings.LastHoleID = holeID(1)
            My.Settings.LastWellID = wellID(1)
            'My.Settings.LastCoreID = coreID(1)
            If sourceDefaultTemplate(1) = "Coring" Then
                My.Settings.LastCoreID = param1(1)
            ElseIf sourceDefaultTemplate(1) = "FormationTops" Then
                My.Settings.LastUserSet = param1(1)
            ElseIf sourceDefaultTemplate(1) = "SWCShots" Or sourceDefaultTemplate(1) = "SWCDescription" Or sourceDefaultTemplate(1) = "RotaryShots" Or sourceDefaultTemplate(1) = "RotaryDescription" Or sourceDefaultTemplate(1) = "OperationalDiary" Or sourceDefaultTemplate(1) = "MWDFEWD" Or sourceDefaultTemplate(1) = "SamplingReportDetail" Or sourceDefaultTemplate(1) = "SamplingReportSummary" Then
                My.Settings.LastRunNo = param1(1)
            ElseIf sourceDefaultTemplate(1) = "LoggingReport" Or sourceDefaultTemplate(1) = "WirelineObserverLog" Or sourceDefaultTemplate(1) = "HornerGeothermal" Then
                My.Settings.LastSuiteNo = param1(1)
            ElseIf sourceDefaultTemplate(1) = "LessonsLearnedCategory" Or sourceDefaultTemplate(1) = "LessonsLearnedFormation" Then
                My.Settings.LastHoleIdMulti = param1(1)
            ElseIf sourceDefaultTemplate(1) = "PlatformSlot" Then
                My.Settings.LastPlatformNo = param1(1)
            ElseIf sourceDefaultTemplate(1) = "SurveyReport" Then
                My.Settings.LastSurveyNo = param1(1)
            ElseIf sourceDefaultTemplate(1) = "DGRReport" Then
                My.Settings.LastDGRNo = param1(1)
            End If
            My.Settings.DefaultReportName = report(1)
            My.Settings.CategoryTemplate = category(1)
            My.Settings.SourceDefaultTemplate = sourceDefaultTemplate(1)
            My.Settings.LastUomFromRWeb5 = uomFromRWeb5(1)
            My.Settings.LastIntervalCuttingsFrom = Nothing
            My.Settings.LastIntervalCuttingsTo = Nothing

            _progressBarReporting.ProgressBar1.Value = _progressBarReporting.ProgressBar1.Value + 1


            ''=================================================================================================
            ''Remark Sementara
            ''=================================================================================================
            ''Add YFC 20150311 -- Add Untuk Passing From Geomin Application or RWEB6
            'ElseIf parms.Length = 10 Then
            '    'parms  = "DataSource=ACER-PC\SQL_2008" "Database=GeominDBOffice" "UserID=sa" "Password=P@ssw0rd" "UserLogin=Operations" "HoleID=a58c7ea7-bf1b-4e2d-a666-9703ad841a60" "WellID=e31d8f12-0a64-4e75-9ea1-8a7a801baf3e" "CategoryTemplate=Geomin" "GeominType=Generate" "PathFile="
            '    'MessageBox.Show("Parms 10 : " & parms(9).ToString())


            '    Dim dataSource As String() = parms(0).Split(New Char() {"="c})
            '    Dim database As String() = parms(1).Split(New Char() {"="c})
            '    Dim userID As String() = parms(2).Split(New Char() {"="c})
            '    Dim password As String() = parms(3).Split(New Char() {"="c})

            '    Dim userLogin As String() = parms(4).Split(New Char() {"="c})
            '    Dim holeID As String() = parms(5).Split(New Char() {"="c})
            '    Dim wellID As String() = parms(6).Split(New Char() {"="c})
            '    Dim categoryTemplate As String() = parms(7).Split(New Char() {"="c})
            '    Dim geominType As String() = parms(8).Split(New Char() {"="c})

            '    'MessageBox.Show("Parms 10 : " & geominType.ToString())

            '    Dim pathFileReport As String() = parms(9).Split(New Char() {"="c})

            '    'MessageBox.Show("Parms 10 : " & pathFileReport.ToString())

            '    Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", dataSource(1), database(1), userID(1), password(1))
            '    'Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", "ACER-PC\SQL_2008", "CONNDB", "sa", "P@ssw0rd")

            '    'Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", "ACER-PC\SQL_2008", "GeominDBOffice", "sa", "P@ssw0rd")


            '    'My.Settings.CommandLineStart = True
            '    'My.Settings.LastConnectionStringUsed = dbConnString
            '    'My.Settings.LastUserName = "Operations" 'userLogin(1)
            '    'My.Settings.LastHoleID = "5ea2d853-0074-4736-8f3a-635f82f23377" 'holeID(1)
            '    'My.Settings.LastWellID = "01b14611-6e39-40cf-8d48-8fc70085ca73" 'wellID(1)
            '    'My.Settings.CategoryTemplate = "Geomin" 'categoryTemplate(1)
            '    'My.Settings.GeominType = "Generate" 'geominType(1)
            '    'My.Settings.PathFileReport = "" ' pathFileReport(1)

            '    My.Settings.CommandLineStart = True
            '    My.Settings.LastConnectionStringUsed = dbConnString
            '    My.Settings.LastUserName = userLogin(1)
            '    My.Settings.LastHoleID = holeID(1)
            '    My.Settings.LastWellID = wellID(1)
            '    My.Settings.CategoryTemplate = categoryTemplate(1)
            '    My.Settings.GeominType = geominType(1)
            '    My.Settings.PathFileReport = pathFileReport(1)



            'My.Settings.LastUserName = "Operations"
            'My.Settings.LastHoleID = "a58c7ea7-bf1b-4e2d-a666-9703ad841a60"
            'My.Settings.LastWellID = "e31d8f12-0a64-4e75-9ea1-8a7a801baf3e"
            'My.Settings.CategoryTemplate = "Geomin"
            'My.Settings.GeominType = "Generate"
            'My.Settings.PathFileReport = ""
            ''=================================================================================================
            ''Remark Sementara
            ''=================================================================================================

        ElseIf parms.Length = 13 Then
            'Untuk Cutting Description with DepthFrom dan DepthTo
            'Dim sourceDefaultTemplate As String() = parms(9).Split(New Char() {"="c})

            'Dim dataSource As String() = parms(0).Split(New Char() {"="c})
            'Dim database As String() = parms(1).Split(New Char() {"="c})
            'Dim userID As String() = parms(2).Split(New Char() {"="c})
            'Dim password As String() = parms(3).Split(New Char() {"="c})
            'Dim userLogin As String() = parms(4).Split(New Char() {"="c})
            'Dim holeID As String() = parms(5).Split(New Char() {"="c})
            'Dim wellID As String() = parms(6).Split(New Char() {"="c})
            'Dim report As String() = parms(7).Split(New Char() {"="c})
            'Dim category As String() = parms(8).Split(New Char() {"="c})
            'Dim uomFromRWeb5 As String() = parms(10).Split(New Char() {"="c})
            'Dim depthFrom As String() = parms(11).Split(New Char() {"="c})
            'Dim depthTo As String() = parms(12).Split(New Char() {"="c})


            'Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", dataSource(1), database(1), userID(1), password(1))
            'My.Settings.CommandLineStart = True
            'My.Settings.LastConnectionStringUsed = dbConnString
            'My.Settings.LastUserName = userLogin(1)
            'My.Settings.LastHoleID = holeID(1)
            'My.Settings.LastWellID = wellID(1)
            'My.Settings.DefaultReportName = report(1)
            'My.Settings.CategoryTemplate = category(1)
            'My.Settings.SourceDefaultTemplate = sourceDefaultTemplate(1)
            'My.Settings.LastUomFromRWeb5 = uomFromRWeb5(1)
            'My.Settings.LastIntervalCuttingsFrom = depthFrom(1)
            'My.Settings.LastIntervalCuttingsTo = depthTo(1)
            'My.Settings.LastMud = Nothing
            '===========================================================
            'Encript Connection String 
            '===========================================================
            Dim cripto As New TextUtility.Cryptograph
            '===========================================================

            Dim sourceDefaultTemplate As String() = parms(9).Split(New Char() {"="c})

            Dim form1 As ProgressBarReportingRWEB5 = New ProgressBarReportingRWEB5()
            _progressBarReporting = form1

            _progressBarReporting.Width = pageWidthReporting
            _progressBarReporting.Height = pageHeightReporting
            _progressBarReporting.StartPosition = Forms.FormStartPosition.CenterScreen
            _progressBarReporting.Show()
            _progressBarReporting.ProgressBar1.Visible = True
            _progressBarReporting.ProgressBar1.Width = _progressBarReporting.Width - 150
            _progressBarReporting.ProgressBar1.Value = 0
            _progressBarReporting.ProgressBar1.Maximum = 20
            _progressBarReporting.ProgressBar1.Minimum = 0
            _progressBarReporting.ProgressBar1.Value = _progressBarReporting.ProgressBar1.Value + 1

            If sourceDefaultTemplate(0) = "SourceDefaultTemplate" Then
                Dim dataSource As String() = parms(0).Split(New Char() {"="c})
                Dim database As String() = parms(1).Split(New Char() {"="c})
                Dim userID As String() = parms(2).Split(New Char() {"="c})
                Dim password As String() = parms(3).Split(New Char() {"="c})
                Dim userLogin As String() = parms(4).Split(New Char() {"="c})
                Dim holeID As String() = parms(5).Split(New Char() {"="c})
                Dim wellID As String() = parms(6).Split(New Char() {"="c})
                Dim report As String() = parms(7).Split(New Char() {"="c})
                Dim category As String() = parms(8).Split(New Char() {"="c})
                Dim uomFromRWeb5 As String() = parms(10).Split(New Char() {"="c})
                Dim depthFrom As String() = parms(11).Split(New Char() {"="c})
                Dim depthTo As String() = parms(12).Split(New Char() {"="c})


                Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", dataSource(1), database(1), userID(1), password(1))
                '===========================================================
                'Encript Connection String 
                '===========================================================
                Dim dbConnStringCripto As String = cripto.Encrypt(dbConnString)
                '===========================================================
                My.Settings.CommandLineStart = True
                'My.Settings.LastConnectionStringUsed = dbConnString
                '===========================================================
                'Encript Connection String 
                '===========================================================
                My.Settings.LastConnectionStringUsed = dbConnStringCripto
                '===========================================================
                My.Settings.LastUserName = userLogin(1)
                My.Settings.LastHoleID = holeID(1)
                My.Settings.LastWellID = wellID(1)
                My.Settings.DefaultReportName = report(1)
                My.Settings.CategoryTemplate = category(1)
                My.Settings.SourceDefaultTemplate = sourceDefaultTemplate(1)
                My.Settings.LastUomFromRWeb5 = uomFromRWeb5(1)
                My.Settings.LastIntervalCuttingsFrom = depthFrom(1)
                My.Settings.LastIntervalCuttingsTo = depthTo(1)
                My.Settings.LastSuiteNo = Nothing
                My.Settings.LastRunNo = Nothing
                My.Settings.LastHoleIdMulti = Nothing
                My.Settings.LastPlatformNo = Nothing
                My.Settings.LastSurveyNo = Nothing
                My.Settings.LastDGRNo = Nothing
            Else
                Dim sourceDefaultTemplate2 As String() = parms(11).Split(New Char() {"="c})

                Dim dataSource2 As String() = parms(0).Split(New Char() {"="c})
                Dim database2 As String() = parms(1).Split(New Char() {"="c})
                Dim userID2 As String() = parms(2).Split(New Char() {"="c})
                Dim password2 As String() = parms(3).Split(New Char() {"="c})
                Dim userLogin2 As String() = parms(4).Split(New Char() {"="c})
                Dim holeID2 As String() = parms(5).Split(New Char() {"="c})
                Dim wellID2 As String() = parms(6).Split(New Char() {"="c})
                Dim suiteID2 As String() = parms(7).Split(New Char() {"="c})
                Dim runID2 As String() = parms(8).Split(New Char() {"="c})
                Dim report2 As String() = parms(9).Split(New Char() {"="c})
                Dim category2 As String() = parms(10).Split(New Char() {"="c})
                Dim uomFromRWeb52 As String() = parms(12).Split(New Char() {"="c})


                Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", dataSource2(1), database2(1), userID2(1), password2(1))
                '===========================================================
                'Encript Connection String 
                '===========================================================
                Dim dbConnStringCripto As String = cripto.Encrypt(dbConnString)
                '===========================================================
                My.Settings.CommandLineStart = True
                'My.Settings.LastConnectionStringUsed = dbConnString
                '===========================================================
                'Encript Connection String 
                '===========================================================
                My.Settings.LastConnectionStringUsed = dbConnStringCripto
                '===========================================================
                My.Settings.LastUserName = userLogin2(1)
                My.Settings.LastHoleID = holeID2(1)
                My.Settings.LastWellID = wellID2(1)
                My.Settings.LastSuiteNo = suiteID2(1)
                My.Settings.LastRunNo = runID2(1)
                My.Settings.DefaultReportName = report2(1)
                My.Settings.CategoryTemplate = category2(1)
                My.Settings.SourceDefaultTemplate = sourceDefaultTemplate2(1)
                My.Settings.LastUomFromRWeb5 = uomFromRWeb52(1)
                My.Settings.LastIntervalCuttingsFrom = Nothing
                My.Settings.LastIntervalCuttingsTo = Nothing
                My.Settings.LastHoleIdMulti = Nothing
                My.Settings.LastPlatformNo = Nothing
                My.Settings.LastSurveyNo = Nothing
                My.Settings.LastDGRNo = Nothing
            End If

            _progressBarReporting.ProgressBar1.Value = _progressBarReporting.ProgressBar1.Value + 1


            'ElseIf parms.Length = 14 Then
            '    'Untuk Coring, Formations, Operational Diary 
            '    Dim sourceDefaultTemplate As String() = parms(12).Split(New Char() {"="c})

            '    Dim dataSource As String() = parms(0).Split(New Char() {"="c})
            '    Dim database As String() = parms(1).Split(New Char() {"="c})
            '    Dim userID As String() = parms(2).Split(New Char() {"="c})
            '    Dim password As String() = parms(3).Split(New Char() {"="c})
            '    Dim userLogin As String() = parms(4).Split(New Char() {"="c})
            '    Dim holeID As String() = parms(5).Split(New Char() {"="c})
            '    Dim wellID As String() = parms(6).Split(New Char() {"="c})
            '    Dim primaryID As String() = parms(7).Split(New Char() {"="c})
            '    Dim mainID As String() = parms(8).Split(New Char() {"="c})
            '    Dim minorID As String() = parms(9).Split(New Char() {"="c})
            '    Dim report As String() = parms(10).Split(New Char() {"="c})
            '    Dim category As String() = parms(11).Split(New Char() {"="c})
            '    Dim uomFromRWeb5 As String() = parms(13).Split(New Char() {"="c})

            '    Dim dbConnString = String.Format("Data Source={0};Initial Catalog={1};User ID={2};Password={3}", dataSource(1), database(1), userID(1), password(1))
            '    My.Settings.CommandLineStart = True
            '    My.Settings.LastConnectionStringUsed = dbConnString
            '    My.Settings.LastUserName = userLogin(1)
            '    My.Settings.LastHoleID = holeID(1)
            '    My.Settings.LastWellID = wellID(1)
            '    If sourceDefaultTemplate(1) = "LessonsLearnedCategory" Or sourceDefaultTemplate(1) = "LessonsLearnedFormation" Then
            '        'My.Settings.LastPrimary = primaryID(1)
            '        'My.Settings.LastMain = mainID(1)
            '        'My.Settings.LastMinor = minorID(1)

            '        My.Settings.LastPrimary = Nothing
            '        My.Settings.LastMain = Nothing
            '        My.Settings.LastMinor = Nothing
            '    End If
            '    My.Settings.DefaultReportName = report(1)
            '    My.Settings.CategoryTemplate = category(1)
            '    My.Settings.SourceDefaultTemplate = sourceDefaultTemplate(1)
            '    My.Settings.LastUomFromRWeb5 = uomFromRWeb5(1)
            '    My.Settings.LastIntervalCuttingsFrom = Nothing
            '    My.Settings.LastIntervalCuttingsTo = Nothing
            '    My.Settings.LastMud = Nothing

        Else

            'If IsProcessRunning("RWebReporting.exe") Then
            '    MsgBox("Reporting module is already loaded.", vbOKOnly + vbExclamation)
            '    Shutdown()
            '    Exit Sub
            'End If

            'If IsProcessRunning() Then
            '    MsgBox("Reporting module is already loaded.", vbOKOnly + vbExclamation)
            '    Exit Sub
            'End If

            My.Settings.CommandLineStart = False
        End If

        ''YFC 20241206
        'If IsProcessRunning("RWebReporting.exe") Then
        '    For Each process1 In Process.GetProcessesByName("RWebReporting.exe")
        '        process1.Kill()
        '        Exit For
        '    Next
        'End If


        My.Settings.Save()

        'MessageBox.Show("my settings path file report : " & My.Settings.PathFileReport.ToString())

        'Ensure a valid connection string exists
        'other wise display database connection
        If Not ValidDataBaseConnection() Then
            Dim loginWindow As New RWebLoginWindow

            If Not loginWindow.ShowDialog = True Then
                Shutdown()
            End If
        End If
    End Sub

    Private Function expired() As Boolean
        '//ARS-20120301
        'Dim expiry As DateTime = New DateTime(2012, 3, 1)
        'If DateTime.Today >= expiry Then
        '    Return True
        'End If

        Return False
    End Function

    Private Function ValidDataBaseConnection() As Boolean
        'by default used the last used
        If Not String.IsNullOrEmpty(My.Settings.LastConnectionStringUsed) Then

            Dim conn As New SqlConnection
            Try
                '===========================================================================================
                'Update Encrypt Database Connection (YFC)
                '===========================================================================================
                Dim cripto As New TextUtility.Cryptograph
                Dim lastConnectionStringUsedDesc As String = cripto.Decrypt(My.Settings.LastConnectionStringUsed)
                conn.ConnectionString = lastConnectionStringUsedDesc
                '===========================================================================================
                'conn.ConnectionString = My.Settings.LastConnectionStringUsed
                conn.Open()

                Dim sql As String
                sql = "select DBVer_Major,DBVer_Minor,DBVer_Build from  dbo.tblAdmin"


                Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(sql, conn)

                Dim reader As SqlDataReader
                reader = cmd.ExecuteReader()

                Dim dt As New DataTable
                dt.Load(reader)

                DataBaseVersion = String.Format("{0}.{1}.{2}", dt.Rows(0).Item("DBVer_Major"), dt.Rows(0).Item("DBVer_Minor"), dt.Rows(0).Item("DBVer_Build"))

                reader.Close()
                cmd.Dispose()

            Catch ex As Exception
                MessageBox.Show("Database connection failed.", My.Application.Info.Title, MessageBoxButton.OK, MessageBoxImage.Error)
                Return False
            End Try

            
            conn.Close()
        Else
            Return False
        End If

        Return True
    End Function

    Private Shared _IsInDesignMode As Boolean?
    Public Shared ReadOnly Property IsInDesignMode() As Boolean
        Get
            If Not _IsInDesignMode.HasValue Then
                _IsInDesignMode = System.ComponentModel.DesignerProperties.GetIsInDesignMode(New DependencyObject())
            End If
            Return _IsInDesignMode.Value
        End Get
    End Property

    'Public Function GetVersion() As String
    '    'Buat function yang menghasilkan versi dari Reporting

    '    Return ""
    'End Function
End Class
