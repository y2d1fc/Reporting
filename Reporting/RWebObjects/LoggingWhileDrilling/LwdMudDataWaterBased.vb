Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LwdMudDataWaterBased
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        'Alkalinity,
        'AlkalinityMin,
        'AlkalinityMax,
        'Lime,
        'LimeMin,
        'LimeMax,
        'NaCl,
        'NaClMin,
        'NaClMax

        Try
            Dim sql = <temp>
                         SELECT 
                            LWDHeader_ID AS 'FilterKey',
                            'Mud Data Water Based' As LWD_Water_Based_Label,
                            LWD_Header.RunNo, 
                            MudName,
                            MudWeight,
                            FViscosity,
                            Chlorides,
                            Corr_Solids_pc,
                            KCL_pc,
                            Rmf,
                            Rm,
                            Rmc,
                            Rmf_Temp,
                            Rm_Temp,
                            Rmc_Temp ,
                            MudWeightMin,
                            MudWeightMax,
                            FViscosityMin,
                            FViscosityMax,
                            ChloridesMin,
                            ChloridesMax,
                            Corr_Solids_pcMin,
                            Corr_Solids_pcMax,
                            KCL_pcMin,
                            KCL_pcMax,
                            CaCl2_WaterMin,
                            CaCl2_WaterMax,
                            PViscosity,
                            PViscosityMin,
                            PViscosityMax,
                            LCM,
                            LCMMin,
                            LCMMax,
                            YieldPoint,
                            YieldPointMin,
                            YieldPointMax,
                            FL_API,
                            FL_APIMin,
                            FL_APIMax,
                            FL_HPHT,
                            FL_HPHTMin,
                            FL_HPHTMax,
                            HGS_pc,
                            HGS_pcMin,
                            HGS_pcMax,
                            PH,
                            PHMin,
                            PHMax,
                            Oil_pc,
                            Oil_pcMin,
                            Oil_pcMax,
                            Water_pc,
                            Water_pcMin,
                            Water_pcMax
                        FROM 
                            LWD_Header 
                            LEFT OUTER JOIN MUD_DATA ON LWD_Header.MudData_ID = MUD_DATA.MudData_ID 
                        WHERE 
                            <%= createSQLFilter("LWDHeader_ID") %> AND 
                            MudType = 0 
                        ORDER BY 
                            RunNo
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("MudWeight", "0.00")
            SetReportFormat("FViscosity", "0.00")
            SetReportFormat("Chlorides", "0.0")

            SetReportFormat("Corr_Solids_pc", "0.00")
            SetReportFormat("KCL_pc", "0.00")
            SetReportFormat("Rmf_Temp", "0.0")
            SetReportFormat("Rmf", "0.0000")
            SetReportFormat("Rmc", "0.0000")
            SetReportFormat("Rmc_Temp", "0.0")


            SetReportFormat("MudWeightMin", "0.00")
            SetReportFormat("MudWeightMax", "0.00")
            SetReportFormat("FViscosityMin", "0.00")
            SetReportFormat("FViscosityMax", "0.00")
            SetReportFormat("ChloridesMin", "0.00")
            SetReportFormat("ChloridesMax", "0.00")
            SetReportFormat("Corr_Solids_pcMin", "0.00")
            SetReportFormat("Corr_Solids_pcMax", "0.00")
            SetReportFormat("KCL_pcMin", "0.00")
            SetReportFormat("KCL_pcMax", "0.00")
            SetReportFormat("CaCl2_WaterMin", "0.00")
            SetReportFormat("CaCl2_WaterMax", "0.00")
            SetReportFormat("PViscosity", "0.00")
            SetReportFormat("PViscosityMin", "0.00")
            SetReportFormat("PViscosityMax", "0.00")
            SetReportFormat("LCM", "0.00")
            SetReportFormat("LCMMin", "0.00")
            SetReportFormat("LCMMax", "0.00")
            SetReportFormat("YieldPoint", "0.00")
            SetReportFormat("YieldPointMin", "0.00")
            SetReportFormat("YieldPointMax", "0.00")
            SetReportFormat("FL_API", "0.00")
            SetReportFormat("FL_APIMin", "0.00")
            SetReportFormat("FL_APIMax", "0.00")
            SetReportFormat("FL_HPHT", "0.00")
            SetReportFormat("FL_HPHTMin", "0.00")
            SetReportFormat("FL_HPHTMax", "0.00")
            SetReportFormat("HGS_pc", "0.00")
            SetReportFormat("HGS_pcMin", "0.00")
            SetReportFormat("HGS_pcMax", "0.00")
            SetReportFormat("PH", "0.00")
            SetReportFormat("PHMin", "0.00")
            SetReportFormat("PHMax", "0.00")
            SetReportFormat("Oil_pc", "0.00")
            SetReportFormat("Oil_pcMin", "0.00")
            SetReportFormat("Oil_pcMax", "0.00")
            SetReportFormat("Water_pc", "0.00")
            SetReportFormat("Water_pcMin", "0.00")
            SetReportFormat("Water_pcMax", "0.00")

            'SetReportFormat("Alkalinity", "0.00")
            'SetReportFormat("AlkalinityMin", "0.00")
            'SetReportFormat("AlkalinityMax", "0.00")
            'SetReportFormat("Lime", "0.00")
            'SetReportFormat("LimeMin", "0.00")
            'SetReportFormat("LimeMax", "0.00")
            'SetReportFormat("NaCl", "0.00")
            'SetReportFormat("NaClMin", "0.00")
            'SetReportFormat("NaClMax", "0.00")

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
                '//ARS-20120116 -- Change DoubleProperty into StringProperty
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
                    Case "RunNo"
                        bp.DisplayName = "Run #"
                    Case "MudName"
                        bp.DisplayName = "Mud Name"

                    Case "MudWeight"
                        bp.DisplayName = "Mud Weight"

                    Case "FViscosity"
                        bp.DisplayName = "Fluid Viscosity"

                    Case "Corr Solids pc"
                        bp.DisplayName = "Corrected Solids %"
                    Case "KCL pc"
                        bp.DisplayName = "KCL %"

                    Case "MudWeightMin"
                        bp.DisplayName = "Mud Weight Min"
                    Case "MudWeightMax"
                        bp.DisplayName = "Mud Weight Max"
                    Case "FViscosityMin"
                        bp.DisplayName = "Fluid Viscosity Min"
                    Case "FViscosityMax"
                        bp.DisplayName = "Fluid Viscosity Max"
                    Case "ChloridesMin"
                        bp.DisplayName = "Chlorides Min"
                    Case "ChloridesMax"
                        bp.DisplayName = "Chlorides Max"
                    Case "Corr_Solids_pcMin"
                        bp.DisplayName = "Corrected Solids Min"
                    Case "Corr_Solids_pcMax"
                        bp.DisplayName = "Corrected Solids Max"
                    Case "KCL_pcMin"
                        bp.DisplayName = "KCL Min"
                    Case "KCL_pcMax"
                        bp.DisplayName = "KCL Max"
                    Case "CaCl2_WaterMin"
                        bp.DisplayName = "CaCl2 Water Min"
                    Case "CaCl2_WaterMax"
                        bp.DisplayName = "CaCl2 Water Max"
                    Case "PViscosity"
                        bp.DisplayName = "Plastic Viscosity"
                    Case "PViscosityMin"
                        bp.DisplayName = "Plastic Viscosity Min"
                    Case "PViscosityMax"
                        bp.DisplayName = "Plastic Viscosity Max"
                    Case "LCM"
                        bp.DisplayName = "LCM"
                    Case "LCMMin"
                        bp.DisplayName = "LCM Min"
                    Case "LCMMax"
                        bp.DisplayName = "LCM Max"
                    Case "YieldPoint"
                        bp.DisplayName = "Yield Point"
                    Case "YieldPointMin"
                        bp.DisplayName = "Yield Point Min"
                    Case "YieldPointMax"
                        bp.DisplayName = "Yield Point Max"
                    Case "FL_API"
                        bp.DisplayName = "Fluid Loss API"
                    Case "FL_APIMin"
                        bp.DisplayName = "Fluid Loss API Min"
                    Case "FL_APIMax"
                        bp.DisplayName = "Fluid Loss API Max"
                    Case "FL_HPHT"
                        bp.DisplayName = "Fluid Loss HPHT"
                    Case "FL_HPHTMin"
                        bp.DisplayName = "Fluid Loss HPHT Min"
                    Case "FL_HPHTMax"
                        bp.DisplayName = "Fluid Loss HPHT Max"
                    Case "HGS_pc"
                        bp.DisplayName = "High Gravity Solids"
                    Case "HGS_pcMin"
                        bp.DisplayName = "High Gravity Solids Min"
                    Case "HGS_pcMax"
                        bp.DisplayName = "High Gravity Solids Max"
                    Case "PH"
                        bp.DisplayName = "pH"
                    Case "PHMin"
                        bp.DisplayName = "pH Min"
                    Case "PHMax"
                        bp.DisplayName = "pH Max"
                    Case "Oil_pc"
                        bp.DisplayName = "Oilpc"
                    Case "Oil_pcMin"
                        bp.DisplayName = "Oilpc Min"
                    Case "Oil_pcMax"
                        bp.DisplayName = "Oilpc Max"
                    Case "Water_pc"
                        bp.DisplayName = "Waterpc"
                    Case "Water_pcMin"
                        bp.DisplayName = "Waterpc Min"
                    Case "Water_pcMax"
                        bp.DisplayName = "Waterpc Max"

                        'Case "Alkalinity"
                        '    bp.DisplayName = "Alkalinity"
                        'Case "AlkalinityMin"
                        '    bp.DisplayName = "Alkalinity Min"
                        'Case "AlkalinityMax"
                        '    bp.DisplayName = "Alkalinity Max"
                        'Case "Lime"
                        '    bp.DisplayName = "Lime"
                        'Case "LimeMin"
                        '    bp.DisplayName = "Lime Min"
                        'Case "LimeMax"
                        '    bp.DisplayName = "Lime Max"
                        'Case "NaCl"
                        '    bp.DisplayName = "NaCl "
                        'Case "NaClMin"
                        '    bp.DisplayName = "NaCl Min"
                        'Case "NaClMax"
                        '    bp.DisplayName = "NaCl Max"


                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "LWD Mud Data Water Based"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDMudDataWaterBased"
        End Get
    End Property

    Public Overrides ReadOnly Property BaseTableName() As String
        Get
            Return "MUD_DATA"
        End Get
    End Property

    Public Overrides ReadOnly Property Category() As String
        Get
            Return "Logging While Drilling"
        End Get
    End Property

    Public Overrides ReadOnly Property Description() As String
        Get
            Return "Contains the LWD Mud Data Water Based data for a well"
        End Get
    End Property
End Class
