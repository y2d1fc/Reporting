Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LwdHoleData
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT 
                            LWD.LWDHeader_ID AS 'FilterKey', 
                            LWD.RunNo, 
                            BR.BitSize,
                            LWD.LWDpipTag,
                            LWD.LWDCsgShoe,
                            LWD.MaxCircBHT,
                            HD.InclStart, 
                            HD.InclEnd, 
                            HD.AzStart, 
                            HD.AzEnd 
                        FROM 
                            LWD_HEADER AS LWD 
                            LEFT OUTER JOIN LWD_HOLE_DATA AS HD ON HD.LWDHeader_ID = LWD.LWDHeader_ID 
                            LEFT OUTER JOIN BitRunData AS BR ON LWD.BitRun_ID = BR.BitRun_ID 
                        WHERE 
                            <%= createSQLFilter("LWD.LWDHeader_ID") %>
                        ORDER BY
                            LWD.RunNo
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetLookupKeyFull("BitSize", "BitRunData")
            SetReportFormat("BitSize", "0.0")
            SetLookupKeyFull("InclStart", "LWD_HOLE_DATA")
            SetReportFormat("InclStart", "0.00")
            SetLookupKeyFull("InclEnd", "LWD_HOLE_DATA")
            SetReportFormat("InclEnd", "0.00")
            SetLookupKeyFull("AzStart", "LWD_HOLE_DATA")
            SetReportFormat("AzStart", "0.00")
            SetLookupKeyFull("AzEnd", "LWD_HOLE_DATA")
            SetReportFormat("AzEnd", "0.00")

            SetReportFormat("MaxCircBHT", "0.00")
            SetReportFormat("LWDCsgShoe", "0.0")
            SetReportFormat("LWDpipTag", "0.0")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "RunNo"
                        bp.DisplayName = "Run #"
                    Case "BitSize"
                        bp.DisplayName = "Bit Size"

                    Case "LWDpipTag"
                        bp.DisplayName = "LWD Pip Tag"

                    Case "LWDCsgShoe"
                        bp.DisplayName = "LWD Casing Shoe"

                    Case "MaxCircBHT"
                        bp.DisplayName = "Max Circ BHT"
                    Case "InclStart"
                        bp.DisplayName = "Inclination Start"
                    Case "InclEnd"
                        bp.DisplayName = "Inclination End"
                    Case "AzStart"
                        bp.DisplayName = "Azimuth Start"
                    Case "AzEnd"
                        bp.DisplayName = "Azimuth End"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "LWD Hole Data"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDHoleData"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "LWD_HEADER"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Logging While Drilling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the LWD Hole Data for a well"
        End Get
    End Property
End Class
