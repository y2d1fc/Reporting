Imports System.Data.SqlClient

Public Class PrimaryDates
    Inherits BaseClass


    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim batchDrilling As Boolean = GetBatchDrilling(rep, wellDefn.WellId)

            If Not batchDrilling Then
                Dim sql = <temp>
                        SELECT 
                            Well,
                            DateOnContract, 
                            Date_on_Location, 
                            Date_TD_Reached as Date_off_Location,
                            Date_Finished, 
                            DateOffContract
                        FROM  
                            Well_Table 
                        WHERE 
                            Seq = <%= SqlGUID(wellDefn.WellId) %>
                          </temp>.Value

                Dim dt = Me.Repository.GetDataTable(sql)

                'Generate default properties based on the data table schema
                GenerateDefaultProperties(dt)

                'loop thru and populate data for the default properties
                LoadData(dt)

                'SetReportFormat("DateOnContract", "dd-MMM-yyyy HH:mm")
                'SetReportFormat("Date_on_Location", "dd-MMM-yyyy HH:mm")
                'SetReportFormat("Date_Finished", "dd-MMM-yyyy HH:mm")
                'SetReportFormat("DateOffContract", "dd-MMM-yyyy HH:mm")
                'SetReportFormat("Date_off_Location", "dd-MMM-yyyy HH:mm")
            Else
                Dim sql = <temp>
                        SELECT 
                            Well
                        FROM  
                            Well_Table 
                        WHERE 
                            Seq = <%= SqlGUID(wellDefn.WellId) %>
                          </temp>.Value

                Dim dt = Me.Repository.GetDataTable(sql)

                'Generate default properties based on the data table schema
                GenerateDefaultProperties(dt)

                'loop thru and populate data for the default properties
                LoadData(dt)

                Dim wellName As BaseProperty = GetProperty("Well")
                Dim dateOnContractPropList As New List(Of BaseProperty.ValueObject)
                Dim dateOnLocationPropList As New List(Of BaseProperty.ValueObject)
                Dim dateOnFinishedPropList As New List(Of BaseProperty.ValueObject)
                Dim dateOffContractPropList As New List(Of BaseProperty.ValueObject)
                Dim dateOffLocationPropList As New List(Of BaseProperty.ValueObject)

                For Each bv As BaseProperty.ValueObject In wellName.BaseValues
                    If Not bv.BaseValue Is Nothing Then
                        Dim sqlDateonContract = <temp>
                                                    select top 1 
                                                        Date_Time_On_Contract as DateOnContract 
                                                    from Drilling_Rig 
                                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_On_Contract is null Order By Phase DESC
                                                </temp>.Value
                        Dim dtDateonContract = Me.Repository.GetDataTable(sqlDateonContract)
                        If dtDateonContract.Rows.Count > 0 Then
                            dateOnContractPropList.Add(New BaseProperty.ValueObject(dtDateonContract.Rows(0)("DateOnContract"), False, bv.BaseKey))
                        Else
                            dateOnContractPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                        End If
                        
                        Dim sqlDateonLocation = <temp>
                                                    select top 1 
                                                        Date_Time_On_Location  as Date_on_Location 
                                                    from Drilling_Rig 
                                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_On_Location is null Order By Phase DESC
                                                </temp>.Value
                        Dim dtDateonLocation = Me.Repository.GetDataTable(sqlDateonLocation)
                        If dtDateonLocation.Rows.Count > 0 Then
                            dateOnLocationPropList.Add(New BaseProperty.ValueObject(dtDateonLocation.Rows(0)("Date_on_Location"), False, bv.BaseKey))
                        Else
                            dateOnLocationPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                        End If
                        
                        Dim sqlDateoffLocation = <temp>
                                                    select top 1 
                                                        Date_Time_Off_Location as Date_off_Location 
                                                    from Drilling_Rig 
                                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Off_Contract is null Order By Phase DESC
                                                </temp>.Value
                        Dim dtDateoffLocation = Me.Repository.GetDataTable(sqlDateoffLocation)
                        If dtDateoffLocation.Rows.Count > 0 Then
                            dateOffContractPropList.Add(New BaseProperty.ValueObject(dtDateoffLocation.Rows(0)("Date_off_Location"), False, bv.BaseKey))
                        Else
                            dateOffContractPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                        End If
                        
                        Dim sqlDateFinished = <temp>
                                                    select top 1 
                                                        Date_Time_Rig_Released  as Date_Finished
                                                    from Drilling_Rig 
                                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Rig_Released is null Order By Phase DESC,  Date_Time_Rig_Released DESC
                                                </temp>.Value
                        Dim dtDateFinished = Me.Repository.GetDataTable(sqlDateFinished)
                        If dtDateFinished.Rows.Count > 0 Then
                            dateOnFinishedPropList.Add(New BaseProperty.ValueObject(dtDateFinished.Rows(0)("Date_Finished"), False, bv.BaseKey))
                        Else
                            dateOnFinishedPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                        End If
                        
                        Dim sqlDateoffContract = <temp>
                                                    select top 1 
                                                        Date_Time_Off_Contract  as DateOffContract
                                                    from Drilling_Rig 
                                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Off_Contract is null Order By Phase DESC
                                                </temp>.Value
                        Dim dtDateoffContract = Me.Repository.GetDataTable(sqlDateoffContract)
                        If dtDateoffContract.Rows.Count > 0 Then
                            dateOffLocationPropList.Add(New BaseProperty.ValueObject(dtDateoffContract.Rows(0)("DateOffContract"), False, bv.BaseKey))
                        Else
                            dateOffLocationPropList.Add(New BaseProperty.ValueObject(Nothing, False, bv.BaseKey))
                        End If

                    End If
                Next

                PropertyList.Add(New DateTimeProperty("DateOnContract", "DateOnContract", Me, dateOnContractPropList))
                PropertyList.Add(New DateTimeProperty("Date_on_Location", "Date_on_Location", Me, dateOnLocationPropList))
                PropertyList.Add(New DateTimeProperty("Date_off_Location", "Date_off_Location", Me, dateOffContractPropList))
                PropertyList.Add(New DateTimeProperty("Date_Finished", "Date_Finished", Me, dateOnFinishedPropList))
                PropertyList.Add(New DateTimeProperty("DateOffContract", "DateOffContract", Me, dateOffLocationPropList))


                'For Each bv As BaseProperty.ValueObject In costCode.BaseValues
                '    If Not bv.BaseValue Is Nothing Then
                '        Dim sqlDateonContract = <temp>
                '                                    select top 1 
                '                                        Date_Time_On_Contract 
                '                                    from Drilling_Rig 
                '                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_On_Contract is null Order By Phase DESC
                '                                </temp>.Value

                '        dateOnContractPropList.Add(New BaseProperty.ValueObject(GetDate(wellDefn, sqlDateonContract, "Date_Time_On_Contract"), False, bv.BaseKey))

                '        Dim sqlDateonLocation = <temp>
                '                                    select top 1 
                '                                        Date_Time_On_Location  
                '                                    from Drilling_Rig 
                '                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_On_Location is null Order By Phase DESC
                '                                </temp>.Value

                '        dateOnLocationPropList.Add(New BaseProperty.ValueObject(GetDate(wellDefn, sqlDateonLocation, "Date_Time_On_Location"), False, bv.BaseKey))

                '        Dim sqlDateFinished = <temp>
                '                                    select top 1 
                '                                        Date_Time_Rig_Released  
                '                                    from Drilling_Rig 
                '                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Rig_Released is null Order By Phase DESC,  Date_Time_Rig_Released DESC
                '                                </temp>.Value

                '        dateOnFinishedPropList.Add(New BaseProperty.ValueObject(GetDate(wellDefn, sqlDateFinished, "Date_Time_Rig_Released"), False, bv.BaseKey))

                '        Dim sqlDateoffContract = <temp>
                '                                    select top 1 
                '                                        Date_Time_Off_Contract  
                '                                    from Drilling_Rig 
                '                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Off_Contract is null Order By Phase DESC
                '                                </temp>.Value

                '        dateOffContractPropList.Add(New BaseProperty.ValueObject(GetDate(wellDefn, sqlDateoffContract, "Date_Time_Off_Contract"), False, bv.BaseKey))

                '        Dim sqlDateoffLocation = <temp>
                '                                    select top 1 
                '                                        Date_Time_Off_Location  
                '                                    from Drilling_Rig 
                '                                    where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Off_Contract is null Order By Phase DESC
                '                                </temp>.Value

                '        dateOffLocationPropList.Add(New BaseProperty.ValueObject(GetDate(wellDefn, sqlDateoffLocation, "Date_Time_Off_Location"), False, bv.BaseKey))

                '    End If
                'Next

                
                'Dim sqlDateonContract = <temp>
                '                            select top 1 
                '                                Date_Time_On_Contract as DateOnContract 
                '                            from Drilling_Rig 
                '                            where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_On_Contract is null Order By Phase DESC
                '                        </temp>.Value

                'GetDate(wellDefn, sqlDateonContract)
                ''PropertyList.Add(GenerateCustomDateProperty("Date_Time_On_Contract", "Date_Time_On_Contract", GetDate(wellDefn, sqlDateonContract)))

                'Dim sqlDateonLocation = <temp>
                '                            select top 1 
                '                                Date_Time_On_Location  as Date_on_Location 
                '                            from Drilling_Rig 
                '                            where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_On_Location is null Order By Phase DESC
                '                        </temp>.Value
                'GetDate(wellDefn, sqlDateonLocation)
                ''PropertyList.Add(GenerateCustomDateProperty("Date_Time_On_Location", "Date_Time_On_Location", GetDate(wellDefn, sqlDateonLocation)))

                'Dim sqlDateoffLocation = <temp>
                '                            select top 1 
                '                                Date_Time_Off_Location as Date_off_Location 
                '                            from Drilling_Rig 
                '                            where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Off_Contract is null Order By Phase DESC
                '                        </temp>.Value
                'GetDate(wellDefn, sqlDateoffLocation)
                ''PropertyList.Add(GenerateCustomDateProperty("Date_Time_Off_Location", "Date_Time_Off_Location", GetDate(wellDefn, sqlDateoffLocation)))


                'Dim sqlDateFinished = <temp>
                '                            select top 1 
                '                                Date_Time_Rig_Released  as Date_Finished
                '                            from Drilling_Rig 
                '                            where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Rig_Released is null Order By Phase DESC,  Date_Time_Rig_Released DESC
                '                        </temp>.Value
                'GetDate(wellDefn, sqlDateFinished)
                ''PropertyList.Add(GenerateCustomDateProperty("Date_Time_Rig_Released", "Date_Time_Rig_Released", GetDate(wellDefn, sqlDateFinished)))

                'Dim sqlDateoffContract = <temp>
                '                            select top 1 
                '                                Date_Time_Off_Contract  as DateOffContract
                '                            from Drilling_Rig 
                '                            where HoleId = <%= SqlGUID(wellDefn.HoleId) %> and not Date_Time_Off_Contract is null Order By Phase DESC
                '                        </temp>.Value
                'GetDate(wellDefn, sqlDateoffContract)
                ''PropertyList.Add(GenerateCustomDateProperty("Date_Time_Off_Contract", "Date_Time_Off_Contract", GetDate(wellDefn, sqlDateoffContract)))

                

                'SetReportFormat("Date_Time_On_Contract", "dd-MMM-yyyy HH:mm")
                'SetReportFormat("Date_Time_On_Location", "dd-MMM-yyyy HH:mm")
                'SetReportFormat("Date_Time_Rig_Released", "dd-MMM-yyyy HH:mm")
                'SetReportFormat("Date_Time_Off_Contract", "dd-MMM-yyyy HH:mm")
                'SetReportFormat("Date_Time_Off_Location", "dd-MMM-yyyy HH:mm")
            End If

            


            ''Set default report format if required
            SetReportFormat("DateOnContract", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_on_Location", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_Finished", "dd-MMM-yyyy HH:mm")
            SetReportFormat("DateOffContract", "dd-MMM-yyyy HH:mm")
            SetReportFormat("Date_off_Location", "dd-MMM-yyyy HH:mm")




            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "DateOnContract"
                        bp.DisplayName = "Date on Contract "
                    Case "DateOffContract"
                        bp.DisplayName = "Date off Contract "
                    Case "Date_off_Location"
                        bp.DisplayName = "Date off Location "
                        'Case "Date_Finished", "Date_Time_Rig_Released"
                        '    bp.DisplayName = "Date Finished "
                        'Case "Date_on_Location", "Date_Time_On_Location"
                        '    bp.DisplayName = "Date on Location "

                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    

    


    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Primary Dates"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "PrimaryDates"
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
            Return "Contains the primary dates for a well"
        End Get
    End Property

End Class
