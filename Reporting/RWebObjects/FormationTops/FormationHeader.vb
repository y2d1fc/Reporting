Imports System.Data.SqlClient

Public Class FormationHeader
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            Well,
                            Permit,
                            Water_Depth,
                            Rig_RT_Above_Datum,
                            Licence_Number,
                            OffShore, 
                            Well_Table.Field AS 'Oil_Field',
                            ElevationType AS 'Permanent_Datum_Desc',
                            Permanent_Datum,
                            GL_Elevation, 
                            WellType
                        FROM  
                            Well_Table 
                            LEFT OUTER JOIN tblSideTrack ON Well_Table.Seq = tblSideTrack.WellID  
                            LEFT OUTER JOIN LU_Well_Elevations ON LU_Well_Elevations.WEAuto = Well_Table.WEAuto 
                        WHERE 
                            HoleID = <%= BaseClass.SqlGUID(wellDefn.HoleId) %>
                      </temp>.Value


            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Water_Depth", "0.0")
            SetReportFormat("Rig_RT_Above_Datum", "0.0")
            SetReportFormat("GL_Elevation", "0.0")


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Formation Header"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "FormationHeader"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Formation Tops"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the formations header data for a well"
        End Get
    End Property
End Class
