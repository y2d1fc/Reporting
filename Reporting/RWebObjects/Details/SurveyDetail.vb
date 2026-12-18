'//ARS-20120225

Imports System.Data.SqlClient
Imports System.Reflection


Public Class SurveyDetail
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                    SELECT 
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
                        Remarks
                    FROM
                        Dir_Survey_Hdr
                    WHERE 
                        Dir_Survey_Hdr.Well_ID = <%= SqlGUID(wellDefn.WellId) %> AND
                        Dir_Survey_Hdr.Hole_ID = <%= SqlGUID(wellDefn.HoleId) %>
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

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
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get
            Return "Contains the survey details for a well"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get
            Return "SurveyDetail"
        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get
            Return "Survey Detail"
        End Get
    End Property
End Class
