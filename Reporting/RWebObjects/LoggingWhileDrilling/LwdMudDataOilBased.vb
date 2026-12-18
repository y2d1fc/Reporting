Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class LwdMudDataOilBased
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        MyBase.New(rep, plist)

        Try
            Dim sql = <temp>
                        SELECT 
                            LWDHeader_ID AS 'FilterKey',
                            'Mud Data Oil Based' As LWD_Oil_Based_Label,
                            LWD_Header.RunNo, 
                            MudName,
                            MudWeight,
                            FViscosity,
                            Corr_Solids_pc,
                            ElectricalStability,
                            WaterPhaseSal,
                            EsterWaterRatio,
                            CaCl2,
                            HotMudWeight,
                            MudWeightMin,
                            MudWeightMax,
                            FViscosityMin,
                            FViscosityMax, 
                            Corr_Solids_pcMin,
                            Corr_Solids_pcMax,
                            ElectricalStabilityMin,
                            ElectricalStabilityMax,
                            WaterPhaseSalMin,
                            WaterPhaseSalMax,
                            EsterWaterRatioMin,
                            EsterWaterRatioMax,
                            CaCl2Min,
                            CaCl2Max,
                            HotMudWeightMin,
                            HotMudWeightMax,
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
                            HGS_pc,
                            HGS_pcMin,
                            HGS_pcMax,
                            Alkalinity,
                            AlkalinityMin,
                            AlkalinityMax,
                            Lime,
                            LimeMin,
                            LimeMax,
                            NaCl,
                            NaClMin,
                            NaClMax
                        FROM 
                            LWD_Header 
                            LEFT OUTER JOIN MUD_DATA ON LWD_Header.MudData_ID = MUD_DATA.MudData_ID 
                        WHERE 
                            <%= createSQLFilter("LWDHeader_ID") %> AND 
                            MudType &lt;&gt; 0 AND 
                            MudType IS NOT NULL 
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
            SetReportFormat("ElectricalStability", "0.0")
            SetReportFormat("Corr_Solids_pc", "0.00")

            SetReportFormat("WaterPhaseSal", "0.00")
            SetReportFormat("CaCl2", "0.00")
            SetReportFormat("HotMudWeight", "0.00")


            SetReportFormat("HotMudWeight", "0.00")
            SetReportFormat("MudWeightMin", "0.00")
            SetReportFormat("MudWeightMax", "0.00")
            SetReportFormat("FViscosityMin", "0.00")
            SetReportFormat("FViscosityMax", "0.00")
            SetReportFormat("Corr_Solids_pcMin", "0.00")
            SetReportFormat("Corr_Solids_pcMax", "0.00")
            SetReportFormat("ElectricalStabilityMin", "0.00")
            SetReportFormat("ElectricalStabilityMax", "0.00")
            SetReportFormat("WaterPhaseSalMin", "0.00")
            SetReportFormat("WaterPhaseSalMax", "0.00")
            SetReportFormat("CaCl2Min", "0.00")
            SetReportFormat("CaCl2Max", "0.00")
            SetReportFormat("HotMudWeightMin", "0.00")
            SetReportFormat("HotMudWeightMax", "0.00")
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
            SetReportFormat("HGS_pc", "0.00")
            SetReportFormat("HGS_pcMin", "0.00")
            SetReportFormat("HGS_pcMax", "0.00")
            SetReportFormat("Alkalinity", "0.00")
            SetReportFormat("AlkalinityMin", "0.00")
            SetReportFormat("AlkalinityMax", "0.00")
            SetReportFormat("Lime", "0.00")
            SetReportFormat("LimeMin", "0.00")
            SetReportFormat("LimeMax", "0.00")
            SetReportFormat("NaCl", "0.00")
            SetReportFormat("NaClMin", "0.00")
            SetReportFormat("NaClMax", "0.00")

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
                    Case "ElectricalStability"
                        bp.DisplayName = "Electrical Stability"
                    Case "WaterPhaseSal"
                        bp.DisplayName = "Water Phase Salinity"
                    Case "EsterWaterRatio"
                        bp.DisplayName = "Ester:Water Ratio"
                    Case "HotMudWeight"
                        bp.DisplayName = "Hot Mud Weight"

                    Case "MudWeightMin"
                        bp.DisplayName = "Mud Weight Min"
                    Case "MudWeightMax"
                        bp.DisplayName = "Mud Weight Max"
                    Case "FViscosityMin"
                        bp.DisplayName = "Fluid Viscosity Min"
                    Case "FViscosityMax"
                        bp.DisplayName = "Fluid Viscosity Max"
                    Case "Corr_Solids_pcMin"
                        bp.DisplayName = "Corrected Solids Min"
                    Case "Corr_Solids_pcMax"
                        bp.DisplayName = "Corrected Solids Max"
                    Case "ElectricalStabilityMin"
                        bp.DisplayName = "Electrical Stability Min"
                    Case "ElectricalStabilityMax"
                        bp.DisplayName = "Electrical Stability Max"
                    Case "WaterPhaseSalMin"
                        bp.DisplayName = "Water Phase Salinity Min"
                    Case "WaterPhaseSalMax"
                        bp.DisplayName = "Water Phase Salinity Max"
                    Case "EsterWaterRatioMin"
                        bp.DisplayName = "EsterWater Ratio Min"
                    Case "EsterWaterRatioMax"
                        bp.DisplayName = "EsterWater Ratio Max"
                    Case "CaCl2Min"
                        bp.DisplayName = "CaCl2 Min"
                    Case "CaCl2Max"
                        bp.DisplayName = "CaCl2 Max"
                    Case "HotMudWeightMin"
                        bp.DisplayName = "Hot Mud Weight Min"
                    Case "HotMudWeightMax"
                        bp.DisplayName = "Hot Mud Weight Max"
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

                    Case "HGS_pc"
                        bp.DisplayName = "High Gravity Solids"
                    Case "HGS_pcMin"
                        bp.DisplayName = "High Gravity Solids Min"
                    Case "HGS_pcMax"
                        bp.DisplayName = "High Gravity Solids Max"

                    Case "Alkalinity"
                        bp.DisplayName = "Alkalinity"
                    Case "AlkalinityMin"
                        bp.DisplayName = "Alkalinity Min"
                    Case "AlkalinityMax"
                        bp.DisplayName = "Alkalinity Max"
                    Case "Lime"
                        bp.DisplayName = "Lime"
                    Case "LimeMin"
                        bp.DisplayName = "Lime Min"
                    Case "LimeMax"
                        bp.DisplayName = "Lime Max"
                    Case "NaCl"
                        bp.DisplayName = "NaCl "
                    Case "NaClMin"
                        bp.DisplayName = "NaCl Min"
                    Case "NaClMax"
                        bp.DisplayName = "NaCl Max"
                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "LWD Mud Data Oil Based"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "LWDMudDataOilBased"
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
            Return "Contains the LWD Mud Data Oil Based data for a well"
        End Get
    End Property
End Class
