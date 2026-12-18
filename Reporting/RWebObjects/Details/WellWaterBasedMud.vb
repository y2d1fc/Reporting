Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class WellWaterBasedMud
    Inherits BaseClass

    Public Sub New(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition)
        MyBase.New(rep)

        Try
            Dim sql = <temp>
                        SELECT 
                            ST.HoleID, 
                            Report_Date,
                            Report_Number,  
                            Mud_Type, 
                            Mud_Weight, 
                            Viscosity, 
                            Fluid_Loss, 
                            HTHP_Flag, 
                            PV, 
                            YP, 
                            Solids_pc, 
                            pH, 
                            Chlorides, 
                            KCL_pc, 
                            HGS_pc_or_ppb, 
                            Oil_pc, 
                            Water_pc,
                            WP_CaCl2,
                            Fluid_Loss_API,
                            LCM,
                            Rmf,
                            Rmf_Temp,
                            Rm,
                            Rm_Temp,
                            Rmc,
                            Rmc_Temp  
                         FROM 
                            Morning_Report_Table AS MR, 
                            tblSidetrack AS ST 
                        WHERE 
                            ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND 
                            MR.HoleID = ST.HoleID AND 
                            MR.Type = 'W' 
                        ORDER BY 
                            MR.Report_Date, 
                            MR.Report_Number
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(SQL)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)

            SetReportFormat("Mud_Weight", "0.00")
            SetReportFormat("Viscosity", "0.00")
            SetReportFormat("Fluid_Loss", "0.00")
            SetReportFormat("PV", "0.00")
            SetReportFormat("YP", "0.00")
            SetReportFormat("Solids_pc", "0.00")
            SetReportFormat("Oil_pc", "0.00")
            SetReportFormat("Water_pc", "0.00")


            SetReportFormat("Fluid_Loss_API", "0.00")
            SetReportFormat("LCM", "0.00")
            SetReportFormat("Rmf", "0.0000")
            SetReportFormat("Rmf_Temp", "0.0")
            SetReportFormat("Rm", "0.0000")
            SetReportFormat("Rm_Temp", "0.0")
            SetReportFormat("Rmc", "0.0000")
            SetReportFormat("Rmc_Temp", "0.0")

            ''Custom properties



            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "HTHP Flag"
                        bp.DisplayName = "HTHP?"
                    Case "PV"
                        bp.DisplayName = "Plastic Viscosity"

                    Case "YP"
                        bp.DisplayName = "Yield Point"

                    Case "Solids pc"
                        bp.DisplayName = "% Solids"

                    Case "KCL pc"
                        bp.DisplayName = "% KCL"
                    Case "Oil pc"
                        bp.DisplayName = "Oil %"
                    Case "Water pc"
                        bp.DisplayName = "Water %"
                    Case "HGS pc or ppb"
                        bp.DisplayName = "HGS"

                    Case "Fluid_Loss_API"
                        bp.DisplayName = "Fluid Loss API"
                    Case "LCM"
                        bp.DisplayName = "LCM"
                    Case "Rmf"
                        bp.DisplayName = "Rmf"
                    Case "Rmf_Temp"
                        bp.DisplayName = "Rmf Temp"
                    Case "Rm"
                        bp.DisplayName = "Rm"
                    Case "Rm_Temp"
                        bp.DisplayName = "Rm Temp"
                    Case "Rmc"
                        bp.DisplayName = "Rmc"
                    Case "Rmc_Temp"
                        bp.DisplayName = "Rmc Temp"


                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Well Water Based Mud"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WellWaterBasedMud"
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
            Return "Contains the Well Water Based mud data for a well"
        End Get
    End Property
End Class
