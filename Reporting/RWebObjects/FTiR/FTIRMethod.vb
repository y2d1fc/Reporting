Imports RWeb.Modules.FTiR
Imports RWeb.Infrastructure
Imports RWeb6.Configuration


Public Class FTIRMethod
    Inherits BaseClass

    Private Function getFactors() As Double()
        Dim path As String = System.Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles) & "\RWeb5\RWebReporting\Lithotype.xml"
        Dim ds As New DataSet()
        Dim dt As New DataTable()
        Dim arl As Double()
        ReDim arl(12)
        Dim fsReadXml As New System.IO.FileStream(path, System.IO.FileMode.Open, IO.FileAccess.Read)
        ds.ReadXml(fsReadXml)

        dt = ds.Tables(1)

        For inti As Integer = 0 To dt.Rows.Count - 1
            arl(inti) = CDbl(dt.Rows(inti)(1))
        Next

        fsReadXml.Close()

        Return arl
    End Function

    Private Function getMineralogyType() As RWeb.Modules.FTiR.MineralogyType

        Dim configFilePath As String = System.IO.Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    RWeb.Infrastructure.Constants.Settings.RWeb6SettingFolderName, RWeb.Infrastructure.Constants.Settings.RWeb6SettingFileName)
        RWeb6Configuration.Current.Load(configFilePath)

        Dim preference = RWeb6Configuration.Current.PreferencesSection
        If (preference.FTIRSetting.MineralogyType = Convert.ToInt32(RWeb.Modules.FTiR.MineralogyType.Original)) Then
            Return MineralogyType.Original
        Else
            Return MineralogyType.Normalized
        End If
    End Function

    Public Function GetGeominDataTable(ByVal rep As RWebObjects.DataRepository, ByVal holeId As String, ByVal typeChart As String) As DataTable
        Dim sql As String = String.Empty
        Dim arl As Double() = getFactors()

        sql = <temp>
                    select 
                        a.HoleId, 
                        a.Source, 
                        a.FromDepth, 
                        a.ToDepth,
                        c.Lithology,  
                        c.Toc, 
                        c.Aromatic,
                        c.Illite, 
                        c.Chlorite, 
                        c.Kaolin, 
                        c.Smectite, 
                        c.Quartz, 
                        c.Plagioclase, 
                        c.Calcite, 
                        c.Dolomite, 
                        c.Siderite,
                        c.Clay,
                        c.Kfeldspar, 
                        IsNull(c.Apatite,0) as Apatite 
                    from 
                    FTIR_DataAll a 
                    inner join FTiR_Sample b on a.FDAAuto = b.SourceId
                    inner join Well_FTiR c on b.WFTIRAuto = c.WFTiRAuto
                    where a.HoleId = <%= holeId %> 
                    Order By a.FromDepth Asc
                  </temp>.Value

        'sql = <temp>
        '            select 
        '                a.HoleId, 
        '                a.Source, 
        '                a.FromDepth, 
        '                a.ToDepth,
        '                c.Lithology,  
        '                c.Toc, 
        '                c.Aromatic,
        '                c.Illite, 
        '                c.Chlorite, 
        '                c.Kaolin, 
        '                c.Smectite, 
        '                c.Quartz, 
        '                c.Plagioclase, 
        '                c.Calcite, 
        '                c.Dolomite, 
        '                c.Siderite,
        '                c.Clay,
        '                c.Kfeldspar, 
        '                IsNull(c.Apatite,0) as Apatite 
        '            from 
        '            (select 
        '              a.CCAuto as Id, 'Coring' as TableSource, 'Coring' as Source,  a.Chip_Depth as FromDepth, null as ToDepth, a.Comments as Comments, b.HoleID as HoleId
        '            from Core_Chips_Table a inner join Core_Header_Table b on a.CHAuto = b.CHAuto
        '            union all
        '            select 
        '             CDAuto as Id, 'Cuttings' as TableSource, 'Cuttings' as Source,  Interval_Top_Depth as FromDepth, Interval_Bottom_Depth as ToDepth, Comments as Comments, HoleID as HoleId
        '            from Cuttings_Description_Header_Table
        '            union all
        '            select 
        '             a.SWCAuto as Id, 'P-SWC' as TableSource, 'P-SWC' as Source,  a.SWC_Depth as FromDepth, null as ToDepth, a.Comments as Comments, c.HoleID as HoleId
        '            from SWC_Shot_Table a inner join Wireline_Run_Table b on a.WRAuto = b.WRAuto inner join Wireline_Header_Table c on b.WHAuto = c.WHAuto
        '            union all
        '            select 
        '             a.MCAuto as Id, 'R-SWC' as TableSource, 'R-SWC' as Source,  a.core_depth as FromDepth, null as ToDepth, a.comments as Comments, c.HoleID as HoleId
        '            from tblMcores a inner join Wireline_Run_Table b on a.WRAUto = b.WRAuto inner join Wireline_Header_Table c on b.WHAuto = c.WHAuto
        '            union all
        '            select 
        '             FOAuto as Id, 'Other' as TableSource, Name as Source,  FromDepth as FromDepth, case when FromDepth = ToDepth then null else ToDepth end as ToDepth, Comments as Comments, HoleID as HoleId
        '            from FTiR_Other) a 
        '            inner join FTiR_Sample b on a.Id = b.SourceId
        '            inner join Well_FTiR c on b.WFTIRAuto = c.WFTiRAuto
        '            where a.HoleId = <%= holeId %> 
        '            Order By a.FromDepth Asc
        '          </temp>.Value

        Dim dtSql = rep.GetDataTable(sql)

        Const cHoleId As String = "FilterKey"
        Const cSource As String = "Source"
        Const cFromDepth As String = "FromDepth"
        Const cToDepth As String = "ToDepth"
        Const cLithology As String = "Lithology"

        'Mineralogy
        Const cIllite As String = "Illite"
        Const cChlorite As String = "Chlorite"
        Const cKaolin As String = "Kaolin"
        Const cSmectite As String = "Smectite"
        Const cQuartz As String = "Quartz"
        Const cPlagioclase As String = "Plagioclase"
        Const cKfeldspar As String = "Kfeldspar"
        Const cApatite As String = "Apatite"
        Const cCalcite As String = "Calcite"
        Const cDolomite As String = "Dolomite"
        Const cSiderite As String = "Siderite"
        Const cAcidInsolube As String = "AcidInsolube"


        'Organics
        Const cAlkane As String = "Alkane"
        Const cAromatic As String = "Aromatic"

        'Brittleness
        Const cBrittlenessJarvis As String = "BrittlenessJarvis"
        Const cBrittleness As String = "Brittleness"
        Const cGasStorageCapacity As String = "GasStorageCapacity"

        'Thermal
        Const cVitriniteReflectance As String = "VitriniteReflectance"
        Const cThermalAlterationIndex As String = " ThermalMaturity"
        Const cOrganicMatterType As String = "OrganicMatterType"




        Dim dt As DataTable = New DataTable()
        dt.Columns.Add(cHoleId, System.Type.GetType("System.Guid"))
        dt.Columns.Add(cSource, System.Type.GetType("System.String"))
        dt.Columns.Add(cFromDepth, System.Type.GetType("System.Double"))
        dt.Columns.Add(cToDepth, System.Type.GetType("System.Double"))


        If typeChart = "Mineralogy" Then
            'dt.Columns.Add(cLithology, System.Type.GetType("System.String"))
            dt.Columns.Add(cIllite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cChlorite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cKaolin, System.Type.GetType("System.Double"))
            dt.Columns.Add(cSmectite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cQuartz, System.Type.GetType("System.Double"))
            dt.Columns.Add(cPlagioclase, System.Type.GetType("System.Double"))
            dt.Columns.Add(cKfeldspar, System.Type.GetType("System.Double"))
            dt.Columns.Add(cApatite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cCalcite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cDolomite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cSiderite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cAcidInsolube, System.Type.GetType("System.Double"))
        ElseIf typeChart = "Organics" Then
            'dt.Columns.Add(cLithology, System.Type.GetType("System.String"))
            dt.Columns.Add(cAlkane, System.Type.GetType("System.Double"))
            dt.Columns.Add(cAromatic, System.Type.GetType("System.Double"))
        ElseIf typeChart = "Brittleness" Then
            dt.Columns.Add(cBrittlenessJarvis, System.Type.GetType("System.Double"))
            dt.Columns.Add(cBrittleness, System.Type.GetType("System.String"))
            dt.Columns.Add(cGasStorageCapacity, System.Type.GetType("System.Double"))
        ElseIf typeChart = "Thermal" Then
            dt.Columns.Add(cVitriniteReflectance, System.Type.GetType("System.Double"))
            dt.Columns.Add(cThermalAlterationIndex, System.Type.GetType("System.Double"))
            dt.Columns.Add(cOrganicMatterType, System.Type.GetType("System.String"))
        End If


        For intCount As Integer = 0 To dtSql.Rows.Count - 1
            Dim dr As DataRow = dt.NewRow()

            dr(cHoleId) = New Guid(dtSql.Rows(intCount)("HoleId").ToString())
            dr(cSource) = dtSql.Rows(intCount)("Source").ToString()
            dr(cFromDepth) = CDbl(dtSql.Rows(intCount)("FromDepth"))
            If dtSql.Rows(intCount)("ToDepth") Is DBNull.Value Then
                dr(cToDepth) = CDbl(dtSql.Rows(intCount)("FromDepth"))
            Else
                dr(cToDepth) = CDbl(dtSql.Rows(intCount)("ToDepth"))
            End If

            Dim dAlkane As Double = CDbl(dtSql.Rows(intCount)("Toc"))
            Dim dAlkaneOri As Double = 0
            If dAlkane < 0 Then
                dAlkane = 0
            End If
            dAlkane = dAlkane * arl(11)
            dAlkaneOri = dAlkane

            Dim dAromatic As Double = CDbl(dtSql.Rows(intCount)("Aromatic"))
            If dAromatic < 0 Then
                dAromatic = 0
            End If
            dAromatic = dAromatic * arl(12)

            Dim dIllite As Double = CDbl(dtSql.Rows(intCount)("Illite"))
            If dIllite < 0 Then
                dIllite = 0
            End If
            dIllite = dIllite * arl(0)

            Dim dChlorite As Double = CDbl(dtSql.Rows(intCount)("Chlorite"))
            If dChlorite < 0 Then
                dChlorite = 0
            End If
            dChlorite = dChlorite * arl(1)

            Dim dKaolin As Double = CDbl(dtSql.Rows(intCount)("Kaolin"))
            If dKaolin < 0 Then
                dKaolin = 0
            End If
            dKaolin = dKaolin * arl(3)


            Dim dSmectite As Double = CDbl(dtSql.Rows(intCount)("Smectite"))
            If dSmectite < 0 Then
                dSmectite = 0
            End If
            dSmectite = dSmectite * arl(10)


            Dim dQuartz As Double = CDbl(dtSql.Rows(intCount)("Quartz"))
            If dQuartz < 0 Then
                dQuartz = 0
            End If
            dQuartz = dQuartz * arl(2)

            Dim dPlagioclase As Double = CDbl(dtSql.Rows(intCount)("Plagioclase"))
            If dPlagioclase < 0 Then
                dPlagioclase = 0
            End If
            dPlagioclase = dPlagioclase * arl(4)

            Dim dKfeldspar As Double = CDbl(dtSql.Rows(intCount)("Kfeldspar"))
            If dKfeldspar < 0 Then
                dKfeldspar = 0
            End If
            dKfeldspar = dKfeldspar * arl(5)


            Dim dApatite As Double = CDbl(dtSql.Rows(intCount)("Apatite"))
            If dApatite < 0 Then
                dApatite = 0
            End If
            dApatite = dApatite * arl(7)

            Dim dCalcite As Double = CDbl(dtSql.Rows(intCount)("Calcite"))
            If dCalcite < 0 Then
                dCalcite = 0
            End If
            dCalcite = dCalcite * arl(8)

            Dim dDolomite As Double = CDbl(dtSql.Rows(intCount)("Dolomite"))
            If dDolomite < 0 Then
                dDolomite = 0
            End If
            dDolomite = dDolomite * arl(9)

            Dim dSiderite As Double = CDbl(dtSql.Rows(intCount)("Siderite"))
            If dSiderite < 0 Then
                dSiderite = 0
            End If
            dSiderite = dSiderite * arl(6)

            Dim dClay As Double = 0
            If dtSql.Rows(intCount)("Clay") IsNot DBNull.Value And dtSql.Rows(intCount)("Clay") IsNot Nothing Then
                dClay = CDbl(dtSql.Rows(intCount)("Clay"))
            End If
            If dClay < 0 Then
                dClay = dIllite + dChlorite + dKaolin + dSmectite
            Else
                dClay = dClay + dIllite + dChlorite + dKaolin + dSmectite
            End If

            Dim dTotal As Double = dCalcite + dChlorite + dDolomite + dIllite + dKaolin + dPlagioclase + dQuartz + dSiderite + dSmectite + dKfeldspar + dApatite
            If typeChart = "Mineralogy" Then
                If getMineralogyType() = MineralogyType.Original Then
                    dTotal = 100
                End If
            End If
            'Dim dTotal As Double = 100 ' dCalcite + dChlorite + dDolomite + dIllite + dKaolin + dPlagioclase + dQuartz + dSiderite + dSmectite + dKfeldspar + dApatite

            Dim dGasStorageCapacity As Double = dAlkane * 7.2396
            Dim dVitriniteReflectance = ((dAromatic / dAlkane) + 11.021) / 16.54
            Dim dGrainsize As Double = dQuartz / dClay


            dIllite = (dIllite / dTotal) * 100
            dChlorite = (dChlorite / dTotal) * 100
            dKaolin = (dKaolin / dTotal) * 100
            dSmectite = (dSmectite / dTotal) * 100
            dQuartz = (dQuartz / dTotal) * 100
            dPlagioclase = (dPlagioclase / dTotal) * 100
            dCalcite = (dCalcite / dTotal) * 100
            dDolomite = (dDolomite / dTotal) * 100
            dSiderite = (dSiderite / dTotal) * 100
            dApatite = (dApatite / dTotal) * 100
            dKfeldspar = (dKfeldspar / dTotal) * 100


            Dim dBrittlenessJarvis As Double = dQuartz / (dQuartz + dCalcite + dClay)

            Dim sBrittleness As String = String.Empty
            If 0.42 < dBrittlenessJarvis And dBrittlenessJarvis < 6 Then
                sBrittleness = "brittle"
            End If

            Dim dThermalAlterationIndex = (dVitriniteReflectance + 2.8193) / 1.3038
            Dim sOrganicMatterType As String = String.Empty

            If dVitriniteReflectance > 0.6 And dVitriniteReflectance < 1.01 Then
                sOrganicMatterType = "Oil"
            ElseIf dVitriniteReflectance > 1.01 And dVitriniteReflectance < 2.01 Then
                sOrganicMatterType = "Wet Gas"
            ElseIf dVitriniteReflectance > 2.01 And dVitriniteReflectance < 3.8 Then
                sOrganicMatterType = "Dry Gas"
            End If

            Dim Grainsize As String = String.Empty
            If dGrainsize > 1.35 Then
                Grainsize = "sandstone"
            Else
                Grainsize = "claystone"
            End If


            Dim listOrder As New List(Of OrderAlias)
            Dim Order As OrderAlias

            Order = New OrderAlias
            Order.ColumnName = "Calcite"
            Order.Value = dCalcite
            Order.Aliass = "limestone"
            listOrder.Add(Order)

            Order = New OrderAlias
            Order.ColumnName = "Dolomite"
            Order.Value = dDolomite
            Order.Aliass = "dolomite"
            listOrder.Add(Order)

            Order = New OrderAlias
            Order.ColumnName = "Smectite"
            Order.Value = dSmectite
            Order.Aliass = "anhydrite"
            listOrder.Add(Order)

            Order = New OrderAlias
            Order.ColumnName = "Quartz + Clay"
            Order.Value = dQuartz + dClay
            Order.Aliass = "clastic"
            listOrder.Add(Order)

            Dim a As OrderAlias = (From b In listOrder Order By b.Value Descending).FirstOrDefault()

            Dim FinalType As String = a.Aliass
            Dim FinalLitho As String = String.Empty

            Dim Prefix As String = String.Empty
            Dim aVal1 As Double = a.Value
            Dim anilai1 As String = String.Empty
            Dim anilai2 As String = String.Empty

            If 10 < dCalcite And dCalcite < aVal1 Then
                anilai1 = "calcitic"
            Else
                anilai1 = String.Empty
            End If

            If 10 < dDolomite And dDolomite < aVal1 Then
                anilai2 = "dolomitic"
            Else
                anilai2 = String.Empty
            End If

            Prefix = anilai1 + anilai2

            If FinalType = "clastic" Then
                FinalLitho = Prefix & " " & Grainsize
            Else
                FinalLitho = Prefix & " " & FinalType
            End If



            If typeChart = "Mineralogy" Then
                'dr(cLithology) = FinalLitho.Trim
                dr(cIllite) = dIllite
                dr(cChlorite) = dChlorite
                dr(cKaolin) = dKaolin
                dr(cSmectite) = dSmectite
                dr(cQuartz) = dQuartz
                dr(cPlagioclase) = dPlagioclase
                dr(cKfeldspar) = dKfeldspar
                dr(cApatite) = dApatite
                dr(cCalcite) = dCalcite
                dr(cDolomite) = dDolomite
                dr(cSiderite) = dSiderite
                dr(cAcidInsolube) = 100 - (dDolomite + dCalcite + dSiderite)
            ElseIf typeChart = "Organics" Then
                'dr(cLithology) = FinalLitho.Trim
                dr(cAlkane) = dAlkane
                dr(cAromatic) = dAromatic
            ElseIf typeChart = "Brittleness" Then
                dr(cBrittlenessJarvis) = dBrittlenessJarvis
                dr(cBrittleness) = sBrittleness
                dr(cGasStorageCapacity) = dGasStorageCapacity
            ElseIf typeChart = "Thermal" Then
                If (dAlkaneOri <= 0) Then
                    dr(cVitriniteReflectance) = DBNull.Value
                    dr(cThermalAlterationIndex) = DBNull.Value
                Else
                    dr(cVitriniteReflectance) = dVitriniteReflectance
                    dr(cThermalAlterationIndex) = dThermalAlterationIndex
                End If

                dr(cOrganicMatterType) = sOrganicMatterType
            End If

            dt.Rows.Add(dr)
        Next

        dt.AcceptChanges()

        Return dt
    End Function


    Public Function GetGeominDGRDataTable(ByVal rep As RWebObjects.DataRepository, ByVal holeId As String, ByVal typeChart As String) As DataTable
        Dim sql As String = String.Empty

        Const cMRAuto As String = "FilterKey"
        Const cSource As String = "Source"
        Const cFromDepth As String = "FromDepth"
        Const cToDepth As String = "ToDepth"
        Const cLithology As String = "Lithology"

        'Mineralogy
        Const cIllite As String = "Illite"
        Const cChlorite As String = "Chlorite"
        Const cKaolin As String = "Kaolin"
        Const cSmectite As String = "Smectite"
        Const cQuartz As String = "Quartz"
        Const cPlagioclase As String = "Plagioclase"
        Const cKfeldspar As String = "Kfeldspar"
        Const cApatite As String = "Apatite"
        Const cCalcite As String = "Calcite"
        Const cDolomite As String = "Dolomite"
        Const cSiderite As String = "Siderite"
        Const cAcidInsolube As String = "AcidInsolube"

        'Organics
        Const cAlkane As String = "Alkane"
        Const cAromatic As String = "Aromatic"

        'Brittleness
        Const cBrittlenessJarvis As String = "BrittlenessJarvis"
        Const cBrittleness As String = "Brittleness"
        Const cGasStorageCapacity As String = "GasStorageCapacity"

        'Thermal
        Const cVitriniteReflectance As String = "VitriniteReflectance"
        Const cThermalAlterationIndex As String = " ThermalMaturity"
        Const cOrganicMatterType As String = "OrganicMatterType"

        Dim dt As DataTable = New DataTable()
        dt.Columns.Add(cMRAuto, System.Type.GetType("System.Guid"))
        dt.Columns.Add(cSource, System.Type.GetType("System.String"))
        dt.Columns.Add(cFromDepth, System.Type.GetType("System.Double"))
        dt.Columns.Add(cToDepth, System.Type.GetType("System.Double"))

        If typeChart = "Mineralogy" Then
            'dt.Columns.Add(cLithology, System.Type.GetType("System.String"))
            dt.Columns.Add(cIllite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cChlorite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cKaolin, System.Type.GetType("System.Double"))
            dt.Columns.Add(cSmectite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cQuartz, System.Type.GetType("System.Double"))
            dt.Columns.Add(cPlagioclase, System.Type.GetType("System.Double"))
            dt.Columns.Add(cKfeldspar, System.Type.GetType("System.Double"))
            dt.Columns.Add(cApatite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cCalcite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cDolomite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cSiderite, System.Type.GetType("System.Double"))
            dt.Columns.Add(cAcidInsolube, System.Type.GetType("System.Double"))
        ElseIf typeChart = "Organics" Then
            'dt.Columns.Add(cLithology, System.Type.GetType("System.String"))
            dt.Columns.Add(cAlkane, System.Type.GetType("System.Double"))
            dt.Columns.Add(cAromatic, System.Type.GetType("System.Double"))
        ElseIf typeChart = "Brittleness" Then
            dt.Columns.Add(cBrittlenessJarvis, System.Type.GetType("System.Double"))
            dt.Columns.Add(cBrittleness, System.Type.GetType("System.String"))
            dt.Columns.Add(cGasStorageCapacity, System.Type.GetType("System.Double"))
        ElseIf typeChart = "Thermal" Then
            dt.Columns.Add(cVitriniteReflectance, System.Type.GetType("System.Double"))
            dt.Columns.Add(cThermalAlterationIndex, System.Type.GetType("System.Double"))
            dt.Columns.Add(cOrganicMatterType, System.Type.GetType("System.String"))
        End If



        Const tandaBegin As String = "<="
        Const tanda As String = "<"
        Dim b6am = (rep.CurrentWell.WellDefn.ReportPeriod = 1)

        'Get Six am, Midnight, Prev Six am and Prev Midnight
        'sql = <temp>
        '            SELECT 
        '                MRAuto, 
        '                Six_am_Depth,
        '                Midnight_Depth,
        '                (SELECT TOP 1 Six_am_Depth FROM Morning_Report_Table X Where X.Report_Date <%= tandaBegin %> DATEADD(d,-1,ZZ.Report_Date) AND <%= createSQLFilter("MRAuto") %> ORDER BY X.Report_Date DESC) As Prev_Six_am_Depth,
        '                (SELECT TOP 1 Midnight_Depth FROM Morning_Report_Table X Where X.Report_Date <%= tandaBegin %> DATEADD(d,-1,ZZ.Report_Date) AND <%= createSQLFilter("MRAuto") %> ORDER BY X.Report_Date DESC) As Prev_Midnight_Depth
        '            FROM 
        '                Morning_Report_Table ZZ
        '            WHERE 
        '                HoleId = <%= holeId %> 
        '            ORDER BY 
        '                Report_Number
        '            </temp>.Value
        sql = <temp>
                    SELECT                          
	                    ZZ.MRAuto, 
	                    ZZ.Six_am_Depth,                         
	                    ZZ.Midnight_Depth,                         
	                    (SELECT TOP 1 Six_am_Depth FROM Morning_Report_Table X Where X.Seq <%= tanda %>  ZZ.Seq AND X.HoleId = <%= holeId %>  ORDER BY X.Seq DESC) As Prev_Six_am_Depth,                         
	                    (SELECT TOP 1 Midnight_Depth FROM Morning_Report_Table X Where X.Seq <%= tanda %> ZZ.Seq AND X.HoleId = <%= holeId %> ORDER BY X.Seq DESC) As Prev_Midnight_Depth                     
	                FROM                          
	                    Morning_Report_Table ZZ                     
	                WHERE ZZ.HoleId = <%= holeId %>                     
	                ORDER BY ZZ.Seq
                    </temp>.Value

        Dim dtDGR = rep.GetDataTable(sql)

        Dim dtGeomin As DataTable = GetGeominDataTable(rep, holeId, typeChart)

        Dim depth As Double = 0
        Dim prevDepth As Double = 0

        If dtDGR.Rows.Count > 0 Then
            For i As Integer = 0 To dtDGR.Rows.Count - 1
                If b6am Then
                    If Not dtDGR.Rows(i)("Six_am_Depth") Is DBNull.Value Then
                        depth = CDbl(dtDGR.Rows(i)("Six_am_Depth"))
                    End If
                    If Not dtDGR.Rows(i)("Prev_Six_am_Depth") Is DBNull.Value Then
                        prevDepth = CDbl(dtDGR.Rows(i)("Prev_Six_am_Depth"))
                    End If
                Else
                    If Not dtDGR.Rows(i)("Midnight_Depth") Is DBNull.Value Then
                        depth = CDbl(dtDGR.Rows(i)("Midnight_Depth"))
                    End If
                    If Not dtDGR.Rows(i)("Prev_Midnight_Depth") Is DBNull.Value Then
                        prevDepth = CDbl(dtDGR.Rows(i)("Prev_Midnight_Depth"))
                    End If
                End If

                Dim dvGeomin As DataView = dtGeomin.DefaultView()
                dvGeomin.Sort = "FromDepth Asc"
                dvGeomin.RowFilter = "FromDepth >= " & prevDepth & " And ToDepth <= " & depth & " "

                Dim dtGeominResult As DataTable = dvGeomin.ToTable()
                If dtGeominResult.Rows.Count > 0 Then
                    For intI As Integer = 0 To dtGeominResult.Rows.Count - 1
                        Dim dr As DataRow = dt.NewRow()

                        dr(cMRAuto) = New Guid(dtDGR.Rows(i)("MRAuto").ToString())
                        dr(cSource) = dtGeominResult.Rows(intI)("Source").ToString()
                        dr(cFromDepth) = CDbl(dtGeominResult.Rows(intI)("FromDepth"))
                        If dtGeominResult.Rows(intI)("ToDepth") Is DBNull.Value Then
                            dr(cToDepth) = CDbl(dtGeominResult.Rows(intI)("FromDepth"))
                        Else
                            dr(cToDepth) = CDbl(dtGeominResult.Rows(intI)("ToDepth"))
                        End If

                        If typeChart = "Mineralogy" Then
                            'dr(cLithology) = dtGeominResult.Rows(intI)(cLithology).ToString()
                            dr(cIllite) = CDbl(dtGeominResult.Rows(intI)(cIllite))
                            dr(cChlorite) = CDbl(dtGeominResult.Rows(intI)(cChlorite))
                            dr(cKaolin) = CDbl(dtGeominResult.Rows(intI)(cKaolin))
                            dr(cSmectite) = CDbl(dtGeominResult.Rows(intI)(cSmectite))
                            dr(cQuartz) = CDbl(dtGeominResult.Rows(intI)(cQuartz))
                            dr(cPlagioclase) = CDbl(dtGeominResult.Rows(intI)(cPlagioclase))
                            dr(cKfeldspar) = CDbl(dtGeominResult.Rows(intI)(cKfeldspar))
                            dr(cApatite) = CDbl(dtGeominResult.Rows(intI)(cApatite))
                            dr(cCalcite) = CDbl(dtGeominResult.Rows(intI)(cCalcite))
                            dr(cDolomite) = CDbl(dtGeominResult.Rows(intI)(cDolomite))
                            dr(cSiderite) = CDbl(dtGeominResult.Rows(intI)(cSiderite))
                            dr(cAcidInsolube) = 100 - (CDbl(dtGeominResult.Rows(intI)(cDolomite)) + CDbl(dtGeominResult.Rows(intI)(cCalcite)) + CDbl(dtGeominResult.Rows(intI)(cSiderite)))
                        ElseIf typeChart = "Organics" Then
                            'dr(cLithology) = dtGeominResult.Rows(intI)(cLithology).ToString()
                            dr(cAlkane) = CDbl(dtGeominResult.Rows(intI)(cAlkane))
                            dr(cAromatic) = CDbl(dtGeominResult.Rows(intI)(cAromatic))
                        ElseIf typeChart = "Brittleness" Then
                            dr(cBrittlenessJarvis) = CDbl(dtGeominResult.Rows(intI)(cBrittlenessJarvis))
                            dr(cBrittleness) = dtGeominResult.Rows(intI)(cBrittleness).ToString()
                            dr(cGasStorageCapacity) = CDbl(dtGeominResult.Rows(intI)(cGasStorageCapacity))
                        ElseIf typeChart = "Thermal" Then
                            If (dtGeominResult.Rows(intI)(cVitriniteReflectance) Is DBNull.Value) Then
                                dr(cVitriniteReflectance) = DBNull.Value
                            Else
                                dr(cVitriniteReflectance) = CDbl(dtGeominResult.Rows(intI)(cVitriniteReflectance))
                            End If

                            If (dtGeominResult.Rows(intI)(cThermalAlterationIndex) Is DBNull.Value) Then
                                dr(cThermalAlterationIndex) = DBNull.Value
                            Else
                                dr(cThermalAlterationIndex) = CDbl(dtGeominResult.Rows(intI)(cThermalAlterationIndex))
                            End If

                            dr(cOrganicMatterType) = dtGeominResult.Rows(intI)(cOrganicMatterType).ToString()
                        End If
                        dt.Rows.Add(dr)
                    Next
                    dt.AcceptChanges()
                End If
            Next
        End If

        dt.AcceptChanges()

        Return dt
    End Function

    Public Overrides ReadOnly Property BaseTableName As String
        Get

        End Get
    End Property

    Public Overrides ReadOnly Property Category As String
        Get

        End Get
    End Property

    Public Overrides ReadOnly Property Description As String
        Get

        End Get
    End Property

    Public Overrides ReadOnly Property InternalName As String
        Get

        End Get
    End Property

    Public Overrides ReadOnly Property Lable As String
        Get

        End Get
    End Property
End Class
