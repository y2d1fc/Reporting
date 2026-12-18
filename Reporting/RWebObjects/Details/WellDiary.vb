Imports System.Data.SqlClient

Public Class WellDiary
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            Dates,
                            Event_Time,
                            Event_Description
                        FROM 
                            Well_Diary_Table
                        WHERE 
                            WellID = <%= SqlGUID(wellDefn.WellId) %> 
                        ORDER BY 
                            Dates,
                            Event_Time
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Event_Time", "HH:mm")

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "Dates"
                        bp.DisplayName = "Event Date"
                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Well Diary"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WellDiary"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Diary_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the well diary"
        End Get
    End Property
End Class


