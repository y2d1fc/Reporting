Imports System.Data.SqlClient

Public Class GasSummary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)
        
        Try
            Dim sql = <temp>
                        SELECT 
                            ST.WellType,
                            GT.Gas_Type AS 'FilterKey',
                            Gas_Top_Depth,
                            Gas_Bottom_Depth,
                            Total_Gas,
                            C1,
                            C2,
                            C3,
                            iC4,
                            nC4,
                            iC5,
                            nC5,
                            (ISNULL(c1,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0), 0)) * 100 AS 'C1_Percent',
                            (ISNULL(c2,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0), 0)) * 100 AS 'C2_Percent',
                            (ISNULL(c3,0) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0), 0)) * 100 AS 'C3_Percent',
                            ((ISNULL(iC4,0) + ISNULL(nC4,0)) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0), 0)) * 100 AS 'C4_Percent',
                            ((ISNULL(iC5,0) + ISNULL(nC5,0)) / NULLIF(ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0), 0)) * 100 AS 'C5_Percent',
                            ISNULL(c1,0) + ISNULL(c2,0) + ISNULL(c3,0) + ISNULL(iC4,0) + ISNULL(nC4,0) + ISNULL(iC5,0) + ISNULL(nC5,0) AS 'Row_Total',
                            GT.CO2,
                            GT.H2S,
                            Wh, 
                            Bh, 
                            Ch 
                        FROM 
                            tblSidetrack AS ST
                            INNER JOIN Morning_Report_Table AS MR ON ST.HoleID = MR.HoleID
                            INNER JOIN Gas_Table AS GT ON MR.MRAuto = GT.MRAuto
                        WHERE 
                            ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND 
                            <%= createSQLFilter("GT.Gas_Type") %> 
                        ORDER BY 
                            GT.Gas_Type,
                            Gas_Top_Depth
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)





            'loop thru and populate data for the default properties
            LoadData(dt)

            'ADD default Filter
            Dim filterPropertyList2 As New List(Of BaseProperty.ValueObject)
            Dim lsi As BaseProperty = GetProperty("Gas_Top_Depth")
            For Each vo As BaseProperty.ValueObject In lsi.BaseValues
                For Each i As DatasetParameter In plist
                    If vo.BaseKey = i.ParameterKey Then
                        filterPropertyList2.Add(New BaseProperty.ValueObject(i.ParameterDescription, False, vo.BaseKey))
                        Exit For
                    End If
                Next
            Next
            PropertyList.Add(New StringProperty("GasSummaryFilter", "GasSummaryFilter", Me, filterPropertyList2))

            'Set default report format if required
            SetReportFormat("Gas_Top_Depth", "0")
            SetReportFormat("Gas_Bottom_Depth", "0")

            SetReportFormat("C1_Percent", "0.00")
            SetReportFormat("C2_Percent", "0.00")
            SetReportFormat("C3_Percent", "0.00")
            SetReportFormat("C4_Percent", "0.00")
            SetReportFormat("C5_Percent", "0.00")

            SetReportFormat("CO2", "0.00")
            SetKeyOverride("CO2", "Gas_TableCO2")
            SetReportFormat("H2S", "0.00")
            SetKeyOverride("H2S", "Gas_TableH2S")

            SetReportFormat("Wh", "0.00")
            SetReportFormat("Bh", "0.00")
            SetReportFormat("Ch", "0.00")


            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"
                    Case "FilterKey"
                        bp.DisplayName = "Gas Type"
                    Case "Row Total"
                        bp.DisplayName = "Total Hydrocarbons"
                    

                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Gas Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "GasSummary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Gas_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the well gas summary"
        End Get
    End Property
End Class
