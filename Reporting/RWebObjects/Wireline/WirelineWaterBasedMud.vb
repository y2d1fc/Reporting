Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class WirelineWaterBasedMud
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            '//YFC 20120430 Add Filter Hole Id
            Dim sql = <temp>
                        SELECT  
                            Wireline_Mud_Table.WHAuto AS 'FilterKey', 
                            Wireline_Header_Table.Suite, 
                            Date_Mud_Check, 
                            Mud_Type, 
                            Mud_Name, 
                            Mud_Weight, 
                            Mud_KCl_pc, 
                            Mud_Chlorides, 
                            Mud_Barite_pc, 
                            Date_Time_Circ_Stopped, 
                            Circ_Time, 
                            Rm, 
                            Rmf, 
                            Rmc, 
                            Rm_Temp, 
                            Rmf_Temp, 
                            Rmc_Temp 
                        FROM 
                            Wireline_Mud_Table 
                            INNER JOIN Wireline_Header_Table ON Wireline_Header_Table.WHAuto = Wireline_Mud_Table.WHAuto 
                            INNER JOIN tblSideTrack ON Wireline_Header_Table.HoleID = tblSideTrack.HoleID
                        WHERE 
                            <%= createSQLFilter("Wireline_Mud_Table.WHAuto") %> AND 
                            Mud_Type = 'W' AND tblSideTrack.HoleID = <%= SqlGUID(wellDefn.HoleId) %>
                        ORDER BY 
                            Wireline_Mud_Table.WHAuto, 
                            Date_Mud_Check
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("MudWeight", "0.00")
            SetReportFormat("Mud_Chlorides", "0.0")

            SetReportFormat("Corr_Solids_pc", "0.00")
            SetReportFormat("Mud_KCl_pc", "0.00")
            SetReportFormat("Mud_Barite_pc", "0.00")
            SetReportFormat("Rmf_Temp", "0.00")
            SetReportFormat("Rmf", "0.0000")
            SetReportFormat("Rmc", "0.0000")
            SetReportFormat("Rm", "0.0000")
            SetReportFormat("Rmc_Temp", "0.00")
            SetReportFormat("Rm_Temp", "0.00")


            SetReportFormat("Date_Time_Circ_Stopped", "dd-MMM-yyyy HH:mm")

            ''Custom properties
            Dim rmf As BaseProperty = GetProperty("Rmf")
            Dim rmf_temp As BaseProperty = GetProperty("Rmf_Temp")

            Dim rm As BaseProperty = GetProperty("Rm")
            Dim rm_temp As BaseProperty = GetProperty("Rm_Temp")

            Dim rmc As BaseProperty = GetProperty("Rmc")
            Dim rmc_temp As BaseProperty = GetProperty("Rmc_Temp")


            Dim rmfPropList As New List(Of BaseProperty.ValueObject)
            Dim rmPropList As New List(Of BaseProperty.ValueObject)
            Dim rmcPropList As New List(Of BaseProperty.ValueObject)

            If dt.Rows.Count > 0 Then
                Dim lbl_rmf_temp As String = rep.Convertor.GetLabel(rmf_temp.LookupKey, wellDefn.WellUomType)
                Dim lbl_rm As String = rep.Convertor.GetLabel(rm.LookupKey, wellDefn.WellUomType)
                Dim lbl_rm_temp As String = rep.Convertor.GetLabel(rm_temp.LookupKey, wellDefn.WellUomType)
                Dim lbl_rmc_temp As String = rep.Convertor.GetLabel(rmc_temp.LookupKey, wellDefn.WellUomType)
                For i As Integer = 0 To dt.Rows.Count - 1
                    Dim rmfDbl As Double = 0
                    Dim rmf_tempDbl As Double = 0
                    Dim rmfStr As String = String.Empty

                    If Not rmf.BaseValues(i).ValueIsNull AndAlso Not rmf_temp.BaseValues(i).ValueIsNull Then
                        If Not rmf.BaseValues(i).ValueIsNull Then
                            rep.Convertor.GetValue(rmf.LookupKey, CDbl(rmf.BaseValues(i).BaseValue), wellDefn.WellUomType, rmfDbl)
                            rmfStr = rmfDbl.ToString("0.0000")
                        Else
                            rmfStr = "?"
                        End If

                        If Not rmf_temp.BaseValues(i).ValueIsNull Then
                            rep.Convertor.GetValue(rmf_temp.LookupKey, CDbl(rmf_temp.BaseValues(i).BaseValue), wellDefn.WellUomType, rmf_tempDbl)
                            rmfStr += " @ " + rmf_tempDbl.ToString("0.00") & " " & lbl_rmf_temp
                        Else
                            rmfStr += " @ ? " & lbl_rmf_temp
                        End If

                    End If
                    rmfPropList.Add(New BaseProperty.ValueObject(rmfStr, False, rmf.BaseValues(i).BaseKey))

                    Dim rmDbl As Double = 0
                    Dim rm_tempDbl As Double = 0
                    Dim rmStr As String = String.Empty

                    If Not rm.BaseValues(i).ValueIsNull AndAlso Not rm_temp.BaseValues(i).ValueIsNull Then
                        If Not rm.BaseValues(i).ValueIsNull Then
                            rep.Convertor.GetValue(rm.LookupKey, CDbl(rm.BaseValues(i).BaseValue), wellDefn.WellUomType, rmDbl)
                            rmStr = rmDbl.ToString("0.0000")
                        Else
                            rmStr = "?"
                        End If

                        If Not rm_temp.BaseValues(i).ValueIsNull Then
                            rep.Convertor.GetValue(rm_temp.LookupKey, CDbl(rm_temp.BaseValues(i).BaseValue), wellDefn.WellUomType, rm_tempDbl)
                            rmStr += " @ " + rm_tempDbl.ToString("0.00") & " " & lbl_rm_temp
                        Else
                            rmStr += " @ ? " & lbl_rm_temp
                        End If

                    End If
                    rmPropList.Add(New BaseProperty.ValueObject(rmStr, False, rm.BaseValues(i).BaseKey))

                    Dim rmcDbl As Double = 0
                    Dim rmc_tempDbl As Double = 0
                    Dim rmcStr As String = String.Empty

                    If Not rmc.BaseValues(i).ValueIsNull AndAlso Not rmc_temp.BaseValues(i).ValueIsNull Then
                        If Not rmc.BaseValues(i).ValueIsNull Then
                            rep.Convertor.GetValue(rmc.LookupKey, CDbl(rmc.BaseValues(i).BaseValue), wellDefn.WellUomType, rmcDbl)
                            rmcStr = rmcDbl.ToString("0.0000")
                        Else
                            rmcStr = "?"
                        End If

                        If Not rmc_temp.BaseValues(i).ValueIsNull Then
                            rep.Convertor.GetValue(rmc_temp.LookupKey, CDbl(rmc_temp.BaseValues(i).BaseValue), wellDefn.WellUomType, rmc_tempDbl)
                            rmcStr += " @ " + rmc_tempDbl.ToString("0.00") & " " & lbl_rmc_temp
                        Else
                            rmcStr += " @ ? " & lbl_rmc_temp
                        End If

                    End If
                    rmcPropList.Add(New BaseProperty.ValueObject(rmcStr, False, rmc.BaseValues(i).BaseKey))



                Next
                '//ARS-20120112 -- Change DoubleProperty into StringProperty
                'PropertyList.Add(New DoubleProperty("RMF_Desc", "RMF", Me, rmfPropList))
                'PropertyList.Add(New DoubleProperty("RM_Desc", "RM", Me, rmPropList))
                'PropertyList.Add(New DoubleProperty("RMC_Desc", "RMC", Me, rmcPropList))
                PropertyList.Add(New StringProperty("RMF_Desc", "RMF", Me, rmfPropList))
                PropertyList.Add(New StringProperty("RM_Desc", "RM", Me, rmPropList))
                PropertyList.Add(New StringProperty("RMC_Desc", "RMC", Me, rmcPropList))
            End If



            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "Mud KCl pc"
                        bp.DisplayName = "Mud KCL %"
                    Case "Mud Barite pc"
                        bp.DisplayName = "Mud Barite %"

                End Select


                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Wireline Water Based Mud"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WirelineWaterBasedMud"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "Wireline_Mud_Table"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Wireline"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the Wireline Water Based mud data for a well"
        End Get
    End Property
End Class
