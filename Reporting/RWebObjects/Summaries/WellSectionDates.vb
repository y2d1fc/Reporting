Imports System.Data.SqlClient

Public Class WellSectionDates
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim batchDrilling As Boolean = GetBatchDrilling(rep, wellDefn.WellId)
            If Not batchDrilling Then
                Dim sql = <temp>
                        SELECT 
                            Sidetrack, 
                            WellType, 
                            ko_date, 
                            td_datetime,
                            Spud_Date,
                            Date_TD_Reached  
                        FROM  
                            Well_Table, 
                            tblSidetrack 
                        WHERE 
                            Well_Table.Seq = tblSidetrack.WellID AND
                            tblSidetrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            ko_depth
                      </temp>.Value

                Dim dt = Me.Repository.GetDataTable(sql)

                'Generate default properties based on the data table schema
                GenerateDefaultProperties(dt)

                'loop thru and populate data for the default properties
                LoadData(dt)
            Else
                Dim sql = <temp>
                                SELECT 
                                    Sidetrack, 
                                    WellType, 
                                    ko_date, 
                                    td_datetime 
                                FROM  
                                    Well_Table, 
                                    tblSidetrack 
                                WHERE 
                                    Well_Table.Seq = tblSidetrack.WellID AND
                                    tblSidetrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                                ORDER BY 
                                    ko_depth
                            </temp>.Value

                Dim dt = Me.Repository.GetDataTable(sql)

                'Generate default properties based on the data table schema
                GenerateDefaultProperties(dt)

                'loop thru and populate data for the default properties
                LoadData(dt)

                Dim sideTrack As BaseProperty = GetProperty("Sidetrack")
                Dim TDReachedDatePropList As New List(Of BaseProperty.ValueObject)
                Dim SpudDatePropList As New List(Of BaseProperty.ValueObject)

                For Each bv As BaseProperty.ValueObject In sideTrack.BaseValues
                    If Not bv.BaseValue Is Nothing Then
                        Dim sqlSpudDate = <temp>
                                                select Top 1 
                                                    Start_Section_Date as 'Spud_Date' 
                                                from Drilling_Phase where HoleId = <%= SqlGUID(wellDefn.HoleId) %> And IsSpud = 1 
                                                Order By Start_Section_Date DESC
                                            </temp>.Value
                        Dim dtSpudDate = Me.Repository.GetDataTable(sqlSpudDate)
                        If dtSpudDate.Rows.Count > 0 Then
                            SpudDatePropList.Add(New BaseProperty.ValueObject(dtSpudDate.Rows(0)("Spud_Date"), False, bv.BaseKey))
                        Else
                            SpudDatePropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                        End If

                        Dim sqlTDReachedDate = <temp>
                                            select Top 1 
                                                Start_Section_Date as 'Date_TD_Reached'
                                            from Drilling_Phase 
                                            where HoleId = <%= SqlGUID(wellDefn.HoleId) %> And IsTdReached = 1 
                                            Order By Start_Section_Date DESC
                                        </temp>.Value
                        Dim dtTDReachedDate = Me.Repository.GetDataTable(sqlTDReachedDate)
                        If dtTDReachedDate.Rows.Count > 0 Then
                            TDReachedDatePropList.Add(New BaseProperty.ValueObject(dtTDReachedDate.Rows(0)("Date_TD_Reached"), False, bv.BaseKey))
                        Else
                            TDReachedDatePropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                        End If
                    End If
                Next

                PropertyList.Add(New DateTimeProperty("Spud_Date", "Spud_Date", Me, SpudDatePropList))
                PropertyList.Add(New DateTimeProperty("Date_TD_Reached", "Date_TD_Reached", Me, TDReachedDatePropList))

            End If

            'Dim sql = <temp>
            '            SELECT 
            '                Spud_Date,
            '                Date_TD_Reached, 
            '                Sidetrack, 
            '                WellType, 
            '                ko_date, 
            '                td_datetime 
            '            FROM  
            '                Well_Table, 
            '                tblSidetrack 
            '            WHERE 
            '                Well_Table.Seq = tblSidetrack.WellID AND
            '                tblSidetrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
            '            ORDER BY 
            '                ko_depth
            '          </temp>.Value

            'Dim dt = Me.Repository.GetDataTable(sql)

            ''Generate default properties based on the data table schema
            'GenerateDefaultProperties(dt)

            ''loop thru and populate data for the default properties
            'LoadData(dt)

            'Generate custom properties if required
            '

            'Set default report format if required
            SetReportFormat("Spud_Date", "dd-MMM-yyyy HH:mm")
            SetReportFormat("ko_Date", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_TD_Reached", "dd-MMM-yyyy HH:mm")
            SetReportFormat("td_datetime", "dd-MMM-yyyy HH:mm")




            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "Sidetrack"
                        bp.DisplayName = "Sidetrack?"
                    Case "WellType"
                        bp.DisplayName = "Well Type"

                    Case "ko date"
                        bp.DisplayName = "Kick Off Date"

                    Case "td datetime"
                        bp.DisplayName = "TD Date"



                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Well Section Dates"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WellSectionDates"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Well_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Summaries"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the section dates for a well"
        End Get
    End Property

End Class
