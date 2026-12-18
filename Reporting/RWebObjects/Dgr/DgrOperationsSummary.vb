Imports System.Data.SqlClient

Public Class DgrOperationsSummary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)

        Try
            'Ensure to set the filterKey for parameterised datasets

            Dim sql = <temp>
                        SELECT 
                            MRAuto AS 'FilterKey', 
                            Report_Date, 
                            H24_Summary AS '24_Hour_Summary', 
                            H24_Plan AS 'Planned_24_Hour_Operation', 
                            Current_Operation, 
                            Formation_Pressure AS 'Formation_Pressure_Estimation', 
                            Sample_Data AS 'Sample_Quality', 
                            Mudlogging AS 'Mud_Logging_Equipment', 
                            MWD_Data AS 'MWD', 
                            Wireline_Data AS 'Wireline', 
                            Remarks, 
                            Calcimetry AS 'Calcimetry_Summary', 
                            Biostratigraphy
                        FROM 
                            Morning_Report_Table  
                        WHERE 
                            <%= createSQLFilter("MRAuto") %> 
                        ORDER BY 
                            Report_Number
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'ADD default Filter
            Dim filterPropertyList As New List(Of BaseProperty.ValueObject)
            Dim lsi As BaseProperty = GetProperty("Report_Date")
            For Each vo As BaseProperty.ValueObject In lsi.BaseValues
                For Each i As DatasetParameter In plist
                    If vo.BaseKey = i.ParameterKey Then
                        filterPropertyList.Add(New BaseProperty.ValueObject(i.ParameterDescription, False, vo.BaseKey))
                        Exit For
                    End If
                Next
            Next
            PropertyList.Add(New StringProperty("DGROperationsFilter", "DGROperationsFilter", Me, filterPropertyList))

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
            Return "DGR Operations Summary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGROperationsSummary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Morning_Report_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Daily Geological Report"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the daily geological report summary information for a well"
        End Get
    End Property

End Class
