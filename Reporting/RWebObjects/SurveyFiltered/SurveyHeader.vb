Imports System.Data.SqlClient
Imports System.Reflection

Public Class SurveyHeader
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                    SELECT 
                        Dir_Survey_ID as 'FilterKey',
                        Survey_Name,
                        Definitive_Survey,
                        North_Ref_ID as North_Reference,
                        Survey_Date,
                        DLS_Method,
                        Single_Shot,
                        Top_Depth_MD,
                        Base_Depth_MD,
                        Top_Depth_TVDRT,
                        Base_Depth_TVDRT,
                        CL_For_Dogleg,
                        Survey_Calculation_Method,
                        Magnetic_Decl,
                        Vert_Sect_Plane,
                        Tie_Point_MD,
                        Tie_Point_TVD,
                        Tie_Point_X_Offset,
                        Tie_Point_Y_Offset,
                        Tie_Point_Incl,
                        Tie_Point_Azim,
                        Remarks,
                        (Select Top 1 Inclination From Dir_Survey_Station Where Dir_Survey_ID = Dir_Survey_Hdr.Dir_Survey_ID Order By Inclination Desc) As Max_Deviation,
                        (Select Top 1 Survey_Depth From Dir_Survey_Station Where Dir_Survey_ID = Dir_Survey_Hdr.Dir_Survey_ID Order By Inclination Desc) As Max_Deviation_Depth
                    FROM
                        Dir_Survey_Hdr 
                    WHERE 
                        Dir_Survey_Hdr.Well_ID = <%= SqlGUID(wellDefn.WellId) %> AND
                        Dir_Survey_Hdr.Hole_ID = <%= SqlGUID(wellDefn.HoleId) %> AND 
                        <%= createSQLFilter("Dir_Survey_Hdr.Dir_Survey_ID") %>
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Max_Deviation", "0.00")
            SetKeyOverride("Max_Deviation", "Dir_Survey_StationInclination")

            SetReportFormat("Max_Deviation_Depth", "0.00")
            SetKeyOverride("Max_Deviation_Depth", "Dir_Survey_StationSurvey_Depth")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub


    Public Overrides ReadOnly Property BaseTableName As String
        Get
            Return "Dir_Survey_Hdr"
        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get
            Return "SurveyFiltered"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "Contains the survey header for a well"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "SurveyHeader"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "Survey Header"
        End Get
    End Property
End Class
