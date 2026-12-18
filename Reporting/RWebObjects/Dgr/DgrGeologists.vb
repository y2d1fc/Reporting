Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class DgrGeologists
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        'get data connection
        'execute query
        'parse the datatable and populate class properties
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT  
                            mrt.MRAuto AS 'FilterKey', 
                            mrt.Report_Date,  
                            People.SName AS 'Surname', 
                            People.FName AS 'First_Name', 
                            People.date_on,
                            People.date_off,
                            People.positionid,
                            CASE ISNULL(people.FName,'') 
                                WHEN '' THEN people.SName 
                                ELSE (people.FName + ' ' + people.SName) 
                            END AS 'Full_Name'
                        FROM 
                            People 
                            INNER JOIN LU_Positions ON People.PositionID = LU_Positions.PositionID AND LU_Positions.PositionType LIKE '%Geol%',
                            Morning_Report_Table AS mrt 
                        WHERE 
                            (People.WellID = <%= SqlGUID(wellDefn.WellId) %> AND 
                            <%= createSQLFilter("MRAuto") %> AND 
                            (People.Date_On &lt;= mrt.Report_Date ) AND 
                            ((People.Date_Off IS NULL) OR (People.Date_Off >= mrt.Report_Date ))) 
                        ORDER BY 
                            People.Seq</temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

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
            PropertyList.Add(New StringProperty("DGRGeologistsFilter", "DGRGeologistsFilter", Me, filterPropertyList))




            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "date on"
                        bp.DisplayName = "Date On"
                    Case "date off"
                        bp.DisplayName = "Date Off"


                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "DGR Geologists"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "DGRGeologists"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "People"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Daily Geological Report"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the daily geological report geoligists for a well"
        End Get
    End Property
End Class
