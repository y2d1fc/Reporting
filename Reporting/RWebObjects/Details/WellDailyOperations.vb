Imports System.Data.SqlClient

Public Class WellDailyOperations
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            ST.WellType,
                            MR.Report_Date, 
                            MR.Report_Number,
                            MR.Midnight_Depth, 
                            MR.H24_Summary 
                        FROM 
                            tblSideTrack AS ST,
                            Morning_Report_Table AS MR 
                        WHERE 
                            ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND 
                            MR.HoleID = ST.HoleID 
                        ORDER BY 
                            MR.Report_Date
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "WellType"
                        bp.DisplayName = "Well Type"
                    Case "H24 Summary"
                        bp.DisplayName = "24 hour Summary"

                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Well Diary Operations"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WellDiaryOperations"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Morning_Report_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Details"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the well diary operations"
        End Get
    End Property
End Class
