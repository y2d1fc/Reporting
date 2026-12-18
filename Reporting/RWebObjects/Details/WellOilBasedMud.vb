Imports System.Data.SqlClient
Imports RWebObjects.BaseProperty

Public Class WellOilBasedMud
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
                            Electrical_Stability, 
                            Ester_Water_Ratio, 
                            Water_Phase_Sal, 
                            WP_CaCl2, 
                            Fluid_Loss_API,
                            LCM,
                            HGS_pc_or_ppb,
                            Hot_Mud_Weight,
                            Alkalinity,
                            Lime,
                            NaCl
                        FROM 
                            Morning_Report_Table AS MR, 
                            tblSidetrack AS ST 
                        WHERE 
                            ST.HoleID = <%= SqlGUID(wellDefn.HoleId) %> AND 
                            MR.HoleID = ST.HoleID AND 
                            MR.Type = 'O' 
                        ORDER BY 
                            MR.Report_Date, 
                            MR.Report_Number
                      </temp>.Value

            Dim dt = Me.Repository.GetDataTable(sql)

            'Generate default properties based on the data table schema
            GenerateDefaultProperties(dt)

            'loop thru and populate data for the default properties
            LoadData(dt)
            SetReportFormat("Mud_Weight", "0.00")
            SetReportFormat("Hot_Mud_Weight", "0.00")
            SetReportFormat("Viscosity", "0.00")
            SetReportFormat("Fluid_Loss", "0.00")
            SetReportFormat("PV", "0.00")
            SetReportFormat("YP", "0.00")
            SetReportFormat("Solids_pc", "0.00")
            SetReportFormat("Electrical_Stability", "0.00")
            SetReportFormat("Ester_Water_Ratio", "0.00")
            SetReportFormat("WP_CaCl2", "0")
            SetReportFormat("HGS_pc_or_ppb", "0.00")

            SetReportFormat("Fluid_Loss_API", "0.00")
            SetReportFormat("LCM", "0.00")
            SetReportFormat("Alkalinity", "0.00")
            SetReportFormat("Lime", "0.00")
            SetReportFormat("NaCl", "0.00")
            ''Custom properties



            'store the parent class name in the property
            For Each bp As BaseProperty In PropertyList
                Select Case bp.DisplayName
                    Case "HTHP Flag"
                        bp.DisplayName = "HTHP?"
                    Case "PV"
                        bp.DisplayName = "Plastic Viscosity"
                    Case "Hot_Mud_Weight"
                        bp.DisplayName = "Hot Mud Weight"
                    Case "HGS pc or ppb"
                        bp.DisplayName = "HGS"

                    Case "YP"
                        bp.DisplayName = "Yield Point"

                    Case "Solids pc"
                        bp.DisplayName = "% Solids"

                    Case "Ester Water Ratio"
                        bp.DisplayName = "Ester:Water Ratio"
                    Case "WP CaCl2"
                        bp.DisplayName = "CaCl2"

                    Case "Fluid_Loss_API"
                        bp.DisplayName = "Fluid Loss API"
                    Case "LCM"
                        bp.DisplayName = "LCM"
                    Case "Alkalinity"
                        bp.DisplayName = "Alkalinity"
                    Case "Lime"
                        bp.DisplayName = "Lime"
                    Case "NaCl"
                        bp.DisplayName = "NaCl"
                End Select

                bp.ParentName = InternalName
            Next

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Sub

    Public Overrides ReadOnly Property Lable() As String
        Get
            Return "Well Oil Based Mud"
        End Get
    End Property

    Public Overrides ReadOnly Property InternalName() As String
        Get
            Return "WellOilBasedMud"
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
            Return "Contains the Well Oil Based mud data for a well"
        End Get
    End Property
End Class
