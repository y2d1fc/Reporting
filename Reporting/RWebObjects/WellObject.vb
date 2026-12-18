Imports System.Data.SqlClient
Imports RWebObjects.Conversion.Conversion



<CLSCompliant(True)>
Public Class WellObject
    Public Event ClassError(ByRef sender As Object, ByRef ex As Exception)  'ARS-20121008

    Protected Overridable Sub OnClassError(ByRef sender As Object, ByVal ex As Exception)   'ARS-20121008
        RaiseEvent ClassError(sender, ex)
    End Sub

    Public Sub New()


    End Sub

    Public Sub New(ByVal wd As WellDefinition)
        WellName = wd.WellName
        ''YFC 20120719
        'DGRDate = wd.DGRDate
        WellDefn = wd
    End Sub

    Private _repository As DataRepository
    Private _wellName As String
    ''YFC 20120719
    'Private _DGRDate As String
    Private _categoryList As List(Of ReportCategory)
    Private _wellDefn As WellDefinition

    Public Property DGRCategory As ReportCategory

    ''YFC 20120719
    'Public Property DGRDate() As String
    '    Get
    '        Return _DGRDate
    '    End Get
    '    Set(ByVal value As String)
    '        _DGRDate = value
    '    End Set
    'End Property

    Public Property WellName() As String
        Get
            Return _wellName
        End Get
        Set(ByVal value As String)
            _wellName = value
        End Set
    End Property

    Private _microsoft_Word As Object
    Public Property MicrosoftWord As Object
        Get
            Return _microsoft_Word
        End Get
        Set(value As Object)
            _microsoft_Word = value
        End Set
    End Property


    Public Property CategoryList() As List(Of ReportCategory)
        Get
            Return _categoryList
        End Get
        Set(ByVal value As List(Of ReportCategory))
            _categoryList = value
        End Set
    End Property

    Public Property WellDefn() As WellDefinition
        Get
            Return _wellDefn
        End Get
        Set(ByVal value As WellDefinition)
            _wellDefn = value
        End Set
    End Property




    Public Sub BuildCategoryList(ByVal rep As DataRepository)
        Me._repository = rep
        'New WirelineTemperatureData(_repository, WellDefn, wirelineParameters),

        Dim bitRecordCache = New BitRecord(_repository, WellDefn)
        Dim surveySummaryCache = New SurveySummary(_repository, WellDefn)
        Dim swcParameters = Me.getSWCParameters()
        Dim wirelineParameters = Me.getWirelineParameters()
        Dim wirelinePressureParameters = Me.getWirelinePressureParameters()
        Dim lwdPressureParamenters = Me.getLWDPressureParameters()
        Dim rotarySidewallParameters = Me.getRotarySideWallParameters()
        Dim coringParameters = Me.getCoringParameters()
        Dim dailyGeologicalReportParameters = Me.getDailyGeologicalReportParameters()
        Dim dailyGeologicalReportForLWDParameters = Me.getDailyGeologicalReportForLWDParameters() 'YFC 20140522
        Dim lwdParameters = Me.getLWDParameters()
        Dim geothermalGradientParamenters = Me.getGeothermalGradientParameters()
        'YFC 20120524
        Dim surverParamenters = Me.getSurveyFilterParameters()

        'Dim getReportShowHide = Me.getReportShowHide()

        Dim objDgrSurvey As New DgrSurvey(_repository, WellDefn)        'ARS-20120803
        Dim last5SurveyDate = Me.getDepthForSurvey(objDgrSurvey.GetDepth()) 'ARS-20120803
        Dim platformSlot = Me.getPlatformSlotParameters()

        Dim objDgr24Survey As New Dgr24Survey(_repository, WellDefn)        'ARS-20120803
        Dim last24SurveyDate As List(Of DatasetParameter)
        Dim getDepthPointer() As Double
        ReDim getDepthPointer(1)
        getDepthPointer = objDgr24Survey.GetDepth()

        If getDepthPointer IsNot Nothing Then
            last24SurveyDate = New List(Of DatasetParameter)
            last24SurveyDate = Me.getDepthForSurvey(getDepthPointer(0), getDepthPointer(1)) 'ARS-20120803
        Else
            last24SurveyDate = New List(Of DatasetParameter)
        End If

        Dim objLessonLearn As New LessonLearn(_repository, WellDefn) 'YFC-20130107
        Dim blnDGRTemplate As Boolean = False
        If WellDefn.DGRDate Is Nothing And WellDefn.DGRDateKey Is Nothing Then
            blnDGRTemplate = True
        End If
        Dim lessonLearnParameters = Me.getPrimaryCategoriesForLessonLearn(blnDGRTemplate) 'YFC-20130107

        'YFC Di Remark Sementara
        'Dim objLessonLearnMW As New LessonLearnMultiWell(_repository)
        'Dim objLinkedDocumentMW As New LinkedDocumentsMultiWell(_repository)
        'Dim objLessonLearnFormationMW As New LessonLearnFormationMultiWell(_repository)
        'Dim objLessonLearnByCategoryCT As New LessonLearnByCategoryCrossTab(_repository)
        'Dim objLessonLearnByFormationCT As New LessonLearnByFormationCrossTab(_repository)
        'Dim objCasingSummaryMW As New CasingSummaryMultiWell(_repository)
        'Dim objCasingDataMW As New CasingSummaryMultiWell(_repository)
        'Dim objFormationTopsMW As New FormationTopsMultiWell(_repository)

        'If _repository.CurrentWell.WellDefn.HoleIdMulti.Count = 0 Then
        '    _repository.CurrentWell.WellDefn.HoleIdMulti.Add(_repository.CurrentHoleId)
        'End If

        Dim lessonLearnMWParameters = Me.getProjectForLessonLearn(_repository.CurrentUser.UserId, _repository.CurrentWell.WellDefn.HoleIdMulti, String.Empty)
        
        Dim populatedtable As String = String.Empty

        Dim dtWellsite As DataTable = Me.getWellsite()



        On Error GoTo errorhandler  'ARS-20121008

        'YFC 20121010
        Me.DGRCategory = New ReportCategory("Daily Geological Report")
        With Me.DGRCategory
            .ISDGRCategory = True
            .DatasetParameterList = dailyGeologicalReportParameters
            .DatasetList = New List(Of BaseClass)
            'YFC Remark Sementara
            populatedtable = "DgrBiostratigraphy"
            .DatasetList.Add(New DgrBiostratigraphy(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrCalcimetry"
            .DatasetList.Add(New DgrCalcimetry(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrGasSummary"
            .DatasetList.Add(New DgrGasSummary(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrGasSummaryBackgroundOnly"
            .DatasetList.Add(New DgrGasSummaryBackgroundOnly(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrGasSummaryOther"
            .DatasetList.Add(New DgrGasSummaryOther(_repository, WellDefn, dailyGeologicalReportParameters))
            'YFC Remark Sementara
            populatedtable = "DgrGasSummaryPeakOnly"
            .DatasetList.Add(New DgrGasSummaryPeakOnly(_repository, WellDefn, dailyGeologicalReportParameters))

            populatedtable = "DgrGasInorganicSummary"
            .DatasetList.Add(New DgrGasInorganicSummary(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrGasInorganicSummaryBackgroundOnly"
            .DatasetList.Add(New DgrGasInorganicSummaryBackgroundOnly(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrGasInorganicSummaryOther"
            .DatasetList.Add(New DgrGasInorganicSummaryOther(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrGasInorganicSummaryPeakOnly"
            .DatasetList.Add(New DgrGasInorganicSummaryPeakOnly(_repository, WellDefn, dailyGeologicalReportParameters))


            populatedtable = "DgrGasInorganicCO2"
            .DatasetList.Add(New DgrGasInorganicCO2(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicCO2", "CO2"))
            populatedtable = "DgrGasInorganicCO2BackgroundOnly"
            .DatasetList.Add(New DgrGasInorganicCO2BackgroundOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicCO2", "CO2"))
            populatedtable = "DgrGasInorganicCO2Other"
            .DatasetList.Add(New DgrGasInorganicCO2Other(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicCO2", "CO2"))
            populatedtable = "DgrGasInorganicCO2PeakOnly"
            .DatasetList.Add(New DgrGasInorganicCO2PeakOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicCO2", "CO2"))

            populatedtable = "DgrGasInorganicH2S"
            .DatasetList.Add(New DgrGasInorganicCO2(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicH2S", "H2S"))
            populatedtable = "DgrGasInorganicH2SBackgroundOnly"
            .DatasetList.Add(New DgrGasInorganicCO2BackgroundOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicH2S", "H2S"))
            populatedtable = "DgrGasInorganicH2SOther"
            .DatasetList.Add(New DgrGasInorganicCO2Other(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicH2S", "H2S"))
            populatedtable = "DgrGasInorganicH2SPeakOnly"
            .DatasetList.Add(New DgrGasInorganicCO2PeakOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicH2S", "H2S"))

            populatedtable = "DgrGasInorganicHe"
            .DatasetList.Add(New DgrGasInorganicCO2(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicHe", "He"))
            populatedtable = "DgrGasInorganicHeBackgroundOnly"
            .DatasetList.Add(New DgrGasInorganicCO2BackgroundOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicHe", "He"))
            populatedtable = "DgrGasInorganicHeOther"
            .DatasetList.Add(New DgrGasInorganicCO2Other(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicHe", "He"))
            populatedtable = "DgrGasInorganicHePeakOnly"
            .DatasetList.Add(New DgrGasInorganicCO2PeakOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicHe", "He"))

            populatedtable = "DgrGasInorganicH2"
            .DatasetList.Add(New DgrGasInorganicCO2(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicH2", "H2"))
            populatedtable = "DgrGasInorganicH2BackgroundOnly"
            .DatasetList.Add(New DgrGasInorganicCO2BackgroundOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicH2", "H2"))
            populatedtable = "DgrGasInorganicH2Other"
            .DatasetList.Add(New DgrGasInorganicCO2Other(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicH2", "H2"))
            populatedtable = "DgrGasInorganicH2PeakOnly"
            .DatasetList.Add(New DgrGasInorganicCO2PeakOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicH2", "H2"))

            populatedtable = "DgrGasInorganicArgon"
            .DatasetList.Add(New DgrGasInorganicCO2(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicArgon", "Argon"))
            populatedtable = "DgrGasInorganicArgonBackgroundOnly"
            .DatasetList.Add(New DgrGasInorganicCO2BackgroundOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicArgon", "Argon"))
            populatedtable = "DgrGasInorganicArgonOther"
            .DatasetList.Add(New DgrGasInorganicCO2Other(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicArgon", "Argon"))
            populatedtable = "DgrGasInorganicArgonPeakOnly"
            .DatasetList.Add(New DgrGasInorganicCO2PeakOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicArgon", "Argon"))

            populatedtable = "DgrGasInorganicO2"
            .DatasetList.Add(New DgrGasInorganicCO2(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicO2", "O2"))
            populatedtable = "DgrGasInorganicO2BackgroundOnly"
            .DatasetList.Add(New DgrGasInorganicCO2BackgroundOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicO2", "O2"))
            populatedtable = "DgrGasInorganicO2Other"
            .DatasetList.Add(New DgrGasInorganicCO2Other(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicO2", "O2"))
            populatedtable = "DgrGasInorganicO2PeakOnly"
            .DatasetList.Add(New DgrGasInorganicCO2PeakOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicO2", "O2"))

            populatedtable = "DgrGasInorganicN2"
            .DatasetList.Add(New DgrGasInorganicCO2(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicN2", "N2"))
            populatedtable = "DgrGasInorganicN2BackgroundOnly"
            .DatasetList.Add(New DgrGasInorganicCO2BackgroundOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicN2", "N2"))
            populatedtable = "DgrGasInorganicN2Other"
            .DatasetList.Add(New DgrGasInorganicCO2Other(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicN2", "N2"))
            populatedtable = "DgrGasInorganicN2PeakOnly"
            .DatasetList.Add(New DgrGasInorganicCO2PeakOnly(_repository, WellDefn, dailyGeologicalReportParameters, "DgrInorganicN2", "N2"))



            populatedtable = "DgrGeologists"
            .DatasetList.Add(New DgrGeologists(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrGeoMinBrittleness"
            .DatasetList.Add(New DGRFTIRBrittleness(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrGeoMinMineralogy"
            .DatasetList.Add(New DGRFTiRMineralogy(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrGeoMinOrganic"
            .DatasetList.Add(New DGRFTiROrganic(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrGeoMinThermal"
            .DatasetList.Add(New DGRFTIRThermal(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrHeader"
            .DatasetList.Add(New DgrHeader(_repository, WellDefn, dailyGeologicalReportParameters, surveySummaryCache))
            populatedtable = "DgrLithologyIntervals"
            .DatasetList.Add(New DgrLithologyIntervals(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache))
            For intI As Integer = 0 To dtWellsite.Rows.Count - 1
                Dim wellSite As Integer = CInt(dtWellsite.Rows(intI)("UserSetID"))
                Dim wellSiteName As String = CStr(dtWellsite.Rows(intI)("UserSetName"))
                If wellSite <> 2 Then
                    populatedtable = "DgrLithology" + wellSiteName.ToString()
                    .DatasetList.Add(New DgrLithology(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache, wellSite, wellSiteName))
                End If
            Next
            populatedtable = "DgrOperationsSummary"
            .DatasetList.Add(New DgrOperationsSummary(_repository, WellDefn, dailyGeologicalReportParameters))
            populatedtable = "DgrFluorescence"
            .DatasetList.Add(New DgrFluorescence(_repository, WellDefn, dailyGeologicalReportParameters))
            'populatedtable = "DgrLithologyIntervals"
            '.DatasetList.Add(New DgrLithologyIntervals(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache))
            'populatedtable = "DgrLithologyIntervalsWellsite"
            '.DatasetList.Add(New DgrLithologyIntervalsWellsite(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache))
        End With


        'Me.DGRCategory = New ReportCategory("Daily Geological Report") With {
        '    .ISDGRCategory = True,
        '    .DatasetParameterList = dailyGeologicalReportParameters,
        '    .DatasetList = New List(Of BaseClass) From {
        '        New DgrHeader(_repository, WellDefn, dailyGeologicalReportParameters, surveySummaryCache),
        '        New DgrOperationsSummary(_repository, WellDefn, dailyGeologicalReportParameters),
        '        New DgrLithologyIntervals(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache),
        '        New DgrFluorescence(_repository, WellDefn, dailyGeologicalReportParameters),
        '        New DgrGasSummary(_repository, WellDefn, dailyGeologicalReportParameters),
        '        New DgrCalcimetry(_repository, WellDefn, dailyGeologicalReportParameters),
        '        New DgrGeologists(_repository, WellDefn, dailyGeologicalReportParameters)
        '        }
        '}

        'Details
        Dim DetailsCategory = New ReportCategory("Details")
        With DetailsCategory
            .DatasetList = New List(Of BaseClass)
            populatedtable = "bitRecordCache"
            .DatasetList.Add(bitRecordCache)
            populatedtable = "Contractor"
            .DatasetList.Add(New Contractor(_repository, WellDefn))
            populatedtable = "BottomHoleLocation"
            .DatasetList.Add(New BottomHoleLocation(_repository, WellDefn))
            populatedtable = "DrillingData"
            .DatasetList.Add(New DrillingData(_repository, WellDefn))
            populatedtable = "GasSummary"
            .DatasetList.Add(New GasSummary(_repository, WellDefn, getGasSummaryParameters()))
            populatedtable = "LithologyIntervals"
            .DatasetList.Add(New LithologyIntervals(_repository, WellDefn))
            populatedtable = "LocationDetail"
            .DatasetList.Add(New LocationDetail(_repository, WellDefn))
            populatedtable = "SurveyDetail"
            .DatasetList.Add(New SurveyDetail(_repository, WellDefn))
            populatedtable = "Target"
            .DatasetList.Add(New Target(_repository, WellDefn))
            populatedtable = "Well_HydrocarbonShows"
            .DatasetList.Add(New Well_HydrocarbonShows(_repository, WellDefn))
            populatedtable = "WellDailyOperations"
            .DatasetList.Add(New WellDailyOperations(_repository, WellDefn))
            populatedtable = "WellDiary"
            .DatasetList.Add(New WellDiary(_repository, WellDefn))
            populatedtable = "WellOilBasedMud"
            .DatasetList.Add(New WellOilBasedMud(_repository, WellDefn))
            populatedtable = "WellWaterBasedMud"
            .DatasetList.Add(New WellWaterBasedMud(_repository, WellDefn))
            populatedtable = "WellTD"
            .DatasetList.Add(New WellTD(_repository, WellDefn))
        End With


        'SurveyFiltered
        Dim SurveyFilteredCategory = New ReportCategory("SurveyFiltered")
        With SurveyFilteredCategory
            .DatasetParameterList = surverParamenters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "SurveyDetails"
            .DatasetList.Add(New SurveyDetails(_repository, WellDefn, surverParamenters))
            populatedtable = "SurveyHeader"
            .DatasetList.Add(New SurveyHeader(_repository, WellDefn, surverParamenters))
        End With


        'SurveyDefinitive YFC 20160317
        Dim SurveyDefinitiveCategory = New ReportCategory("SurveyDefinitive")
        With SurveyDefinitiveCategory
            .DatasetList = New List(Of BaseClass)
            populatedtable = "SurveyDefinitiveDetails"
            .DatasetList.Add(New SurveyDDetails(_repository, WellDefn))
            populatedtable = "SurveyDefinitiveHeader"
            .DatasetList.Add(New SurveyDHeader(_repository, WellDefn))
        End With


        'DGR LWD
        Dim DGRLWDToolCategory = New ReportCategory("DGR LWD Tool")
        With DGRLWDToolCategory
            .DatasetParameterList = dailyGeologicalReportForLWDParameters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "DGRLWDTool"
            .DatasetList.Add(New DgrLwdTool(_repository, WellDefn, dailyGeologicalReportForLWDParameters))
        End With


        'Cuttings Descriptions
        Dim CuttingsDescriptionsCategory = New ReportCategory("Cuttings Descriptions")
        With CuttingsDescriptionsCategory
            '.DatasetParameterList = lessonLearnMWParameters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "CuttingsDescriptions"
            .DatasetList.Add(New CuttingsDescriptions(_repository)) ', WellDefn)) ', lessonLearnMWParameters))
        End With

        'Summaries
        Dim SummariesCategory = New ReportCategory("Summaries")
        With SummariesCategory
            .DatasetList = New List(Of BaseClass)
            populatedtable = "CasingSummary"
            .DatasetList.Add(New CasingSummary(_repository, WellDefn))
            populatedtable = "CoringSummary"
            .DatasetList.Add(New CoringSummary(_repository, WellDefn))
            populatedtable = "DrillingSummary"
            .DatasetList.Add(New DrillingSummary(_repository, WellDefn))
            populatedtable = "FormationTopsSummary"
            .DatasetList.Add(New FormationTopsSummary(_repository, WellDefn))
            populatedtable = "GeologicalSummary"
            .DatasetList.Add(New GeologicalSummary(_repository, WellDefn))
            populatedtable = "HoleSummary"
            .DatasetList.Add(New HoleSummary(_repository, WellDefn))
            populatedtable = "LWDSummary"
            .DatasetList.Add(New LWDSummary(_repository, WellDefn))
            populatedtable = "ParticipatingInterests"
            .DatasetList.Add(New ParticipatingInterests(_repository, WellDefn))
            populatedtable = "PrimaryDates"
            .DatasetList.Add(New PrimaryDates(_repository, WellDefn))
            populatedtable = "RotaryCoringSummary"
            .DatasetList.Add(New RotaryCoringSummary(_repository, WellDefn))
            populatedtable = "SideWallCoreShotSummary"
            .DatasetList.Add(New SideWallCoreShotSummary(_repository, WellDefn))
            populatedtable = "SummaryTemperatureData"
            .DatasetList.Add(New SummaryTemperatureData(_repository, WellDefn))
            populatedtable = "surveySummaryCache"
            .DatasetList.Add(surveySummaryCache)
            populatedtable = "WellCompletionDetails"
            .DatasetList.Add(New WellCompletionDetails(_repository, WellDefn))
            populatedtable = "WellSectionDates"
            .DatasetList.Add(New WellSectionDates(_repository, WellDefn))
            populatedtable = "WellStatus"
            .DatasetList.Add(New WellStatus(_repository, WellDefn))
        End With

        'Personnel
        Dim PersonnelCategory = New ReportCategory("Personnel")
        With PersonnelCategory
            .DatasetList = New List(Of BaseClass)
            populatedtable = "Drilling Supervisor"
            .DatasetList.Add(New DrillingSupervisor(_repository, WellDefn))
            populatedtable = "Geologist"
            .DatasetList.Add(New Geologist(_repository, WellDefn))
            populatedtable = "PersonnelSummary"
            .DatasetList.Add(New PersonnelSummary(_repository, WellDefn))
            populatedtable = "Well Geologist"
            .DatasetList.Add(New WellGeologist(_repository, WellDefn))
        End With

        'SWC Shots
        Dim SWCShotsCategory = New ReportCategory("SWC Shots")
        With SWCShotsCategory
            .DatasetParameterList = swcParameters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "SwcHeaderData"
            .DatasetList.Add(New SwcHeaderData(_repository, WellDefn, swcParameters))
            populatedtable = "SwcShotData"
            .DatasetList.Add(New SwcShotData(_repository, WellDefn, swcParameters))
            populatedtable = "SwcShotDescription"
            .DatasetList.Add(New SwcShotDescription(_repository, WellDefn, swcParameters))
            populatedtable = "SwcShotRemarks"
            .DatasetList.Add(New SwcShotRemarks(_repository, WellDefn, swcParameters))
            populatedtable = "SwcTotalsData"
            .DatasetList.Add(New SwcTotalsData(_repository, WellDefn, swcParameters))
        End With

        Dim WirelineCategories = New ReportCategory("Wireline")
        With WirelineCategories
            .DatasetParameterList = wirelineParameters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "WirelineCasingData"
            .DatasetList.Add(New WirelineCasingData(_repository, WellDefn, wirelineParameters))
            populatedtable = "WirelineLogingCrossTab"
            .DatasetList.Add(New WirelineLogingCrossTab(_repository, WellDefn, wirelineParameters))
            populatedtable = "WirelineLogingDetailCrossTab"
            .DatasetList.Add(New WirelineLogingDetailCrossTab(_repository, WellDefn, wirelineParameters))
            populatedtable = "WirelineOilBasedMud"
            .DatasetList.Add(New WirelineOilBasedMud(_repository, WellDefn, wirelineParameters))
            populatedtable = "WirelineOperationsData"
            .DatasetList.Add(New WirelineOperationsData(_repository, WellDefn, wirelineParameters))
            populatedtable = "WirelineRunSummaryData"
            .DatasetList.Add(New WirelineRunSummaryData(_repository, WellDefn, wirelineParameters))
            populatedtable = "WirelineWaterBasedMud"
            .DatasetList.Add(New WirelineWaterBasedMud(_repository, WellDefn, wirelineParameters))
            populatedtable = "WirelineWellData"
            .DatasetList.Add(New WirelineWellData(_repository, WellDefn, wirelineParameters))
        End With

        'Wireline Temperature
        Dim WirelineTemperatureCategories = New ReportCategory("Wireline Temperature")
        With WirelineTemperatureCategories
            .DatasetParameterList = geothermalGradientParamenters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "GeothermalGradient"
            .DatasetList.Add(New GeothermalGradient(_repository, WellDefn, geothermalGradientParamenters))
            populatedtable = "GeothermalGradientCorrection"
            .DatasetList.Add(New GeothermalGradientCorrection(_repository, WellDefn, geothermalGradientParamenters))
            populatedtable = "GeothermalGradientNormalize"
            .DatasetList.Add(New GeothermalGradientNormalize(_repository, WellDefn, geothermalGradientParamenters))
            populatedtable = "WirelineHornerDetail"
            .DatasetList.Add(New WirelineHornerDetail(_repository, WellDefn, geothermalGradientParamenters))
            populatedtable = "WirelineHornerHeader"
            .DatasetList.Add(New WirelineHornerHeader(_repository, WellDefn, geothermalGradientParamenters))
            populatedtable = "WirelineHornerSummary"
            .DatasetList.Add(New WirelineHornerSummary(_repository, WellDefn, geothermalGradientParamenters))
        End With

        'Wireline Pressures
        Dim WirelinePressuresCategories = New ReportCategory("Wireline Pressures")
        With WirelinePressuresCategories
            .DatasetParameterList = wirelinePressureParameters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "WirelinePressureCrosstab"
            .DatasetList.Add(New WirelinePressureCrosstab(_repository, WellDefn, wirelinePressureParameters))
            populatedtable = "WirelinePressureData"
            .DatasetList.Add(New WirelinePressureData(_repository, WellDefn, wirelinePressureParameters))
            populatedtable = "WirelinePressureRunData"
            .DatasetList.Add(New WirelinePressureRunData(_repository, WellDefn, wirelinePressureParameters))
            populatedtable = "WirelinePressureToolData"
            .DatasetList.Add(New WirelinePressureToolData(_repository, WellDefn, wirelinePressureParameters))
        End With

        'Wireline Pressures
        Dim LWDCategories = New ReportCategory("LWD Pressures")
        With LWDCategories
            .DatasetParameterList = lwdPressureParamenters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "LWDPressureCrosstab"
            .DatasetList.Add(New LWDPressureCrossTab(_repository, WellDefn, lwdPressureParamenters))
            populatedtable = "LWDPressureData"
            .DatasetList.Add(New LWDPressureData(_repository, WellDefn, lwdPressureParamenters))
            populatedtable = "LWDPressureRunData"
            .DatasetList.Add(New LWDPressureRunData(_repository, WellDefn, lwdPressureParamenters))
            populatedtable = "LWDPressureToolData"
            .DatasetList.Add(New LWDPressureToolData(_repository, WellDefn, lwdPressureParamenters))
        End With

        'Wireline Sampling
        Dim WirelineSamplingCategories = New ReportCategory("Wireline Sampling")
        With WirelineSamplingCategories
            .DatasetParameterList = wirelinePressureParameters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "WirelineSampleFluid"
            .DatasetList.Add(New WirelineSampleFluid(_repository, WellDefn, wirelinePressureParameters))
            populatedtable = "WirelineSampleGeneral"
            .DatasetList.Add(New WirelineSampleGeneral(_repository, WellDefn, wirelinePressureParameters))
            populatedtable = "WirelineSampleHeader"
            .DatasetList.Add(New WirelineSampleHeader(_repository, WellDefn, wirelinePressureParameters))
            populatedtable = "WirelineSampleHydrocarbonFluid"
            .DatasetList.Add(New WirelineSampleHydrocarbonFluid(_repository, WellDefn, wirelinePressureParameters))
            populatedtable = "WirelineSampleHydrocarbonGas"
            .DatasetList.Add(New WirelineSampleHydrocarbonGas(_repository, WellDefn, wirelinePressureParameters))
        End With

        'Rotary SWC
        Dim RotarySWCCategories = New ReportCategory("Rotary SWC")
        With RotarySWCCategories
            .DatasetParameterList = rotarySidewallParameters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "RotarySwcData"
            .DatasetList.Add(New RotarySwcData(_repository, WellDefn, rotarySidewallParameters))
            populatedtable = "RotarySwcDescription"
            .DatasetList.Add(New RotarySwcDescription(_repository, WellDefn, rotarySidewallParameters))
            populatedtable = "RotarySwcHeader"
            .DatasetList.Add(New RotarySwcHeader(_repository, WellDefn, rotarySidewallParameters))
        End With

        'Coring
        Dim CoringCategories = New ReportCategory("Coring")
        With CoringCategories
            .DatasetParameterList = coringParameters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "CoringDescription"
            .DatasetList.Add(New CoringDescription(_repository, WellDefn, coringParameters))
            populatedtable = "CoringHeader"
            .DatasetList.Add(New CoringHeader(_repository, WellDefn, coringParameters))
        End With

        'Formation Tops
        Dim FormationTopsCategories = New ReportCategory("Formation Tops")
        With FormationTopsCategories
            .DatasetList = New List(Of BaseClass)
            populatedtable = "FormationHeader"
            .DatasetList.Add(New FormationHeader(_repository, WellDefn))
            populatedtable = "FormationTops"
            .DatasetList.Add(New FormationTops(_repository, WellDefn))
            populatedtable = "FormationTopsFiltered"
            .DatasetList.Add(New FormationTopsFiltered(_repository, WellDefn, getUserSetParameters))
        End With

        'Formation Top Defined
        Dim FormationTopDefinedCategories = New ReportCategory("Formation Top Defined")
        With FormationTopDefinedCategories
            .DatasetParameterList = getUserSetParameters()
            .DatasetList = New List(Of BaseClass)
            populatedtable = "FormationTopsFilteredDf"
            .DatasetList.Add(New FormationTopsFilteredDf(_repository, WellDefn, getUserSetParameters))
            populatedtable = "Lithology"
            .DatasetList.Add(New FormationTopsDefinedLithologyIntervals(_repository, WellDefn, getUserSetParameters, dtWellsite, bitRecordCache))

            'populatedtable = "DgrLithologyIntervals"
            '.DatasetList.Add(New DgrLithologyIntervals(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache))
            'For intI As Integer = 0 To dtWellsite.Rows.Count - 1
            '    Dim wellSite As Integer = CInt(dtWellsite.Rows(intI)("UserSetID"))
            '    Dim wellSiteName As String = CStr(dtWellsite.Rows(intI)("UserSetName"))
            '    If wellSite <> 2 Then
            '        populatedtable = "DgrLithology" + wellSiteName.ToString()
            '        .DatasetList.Add(New DgrLithology(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache, wellSite, wellSiteName))
            '    End If
            'Next
        End With

        'Logging While Drilling
        Dim LoggingWhileDrillingCategories = New ReportCategory("Logging While Drilling")
        With LoggingWhileDrillingCategories
            .DatasetParameterList = lwdParameters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "LwdBitData"
            .DatasetList.Add(New LwdBitData(_repository, WellDefn, lwdParameters))
            populatedtable = "LWDCrosstab"
            .DatasetList.Add(New LWDCrosstab(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdDataAcquisition"
            .DatasetList.Add(New LwdDataAcquisition(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdDrillingData"
            .DatasetList.Add(New LwdDrillingData(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdHoleData"
            .DatasetList.Add(New LwdHoleData(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdMudDataOilBased"
            .DatasetList.Add(New LwdMudDataOilBased(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdMudDataWaterBased"
            .DatasetList.Add(New LwdMudDataWaterBased(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdOperations"
            .DatasetList.Add(New LwdOperations(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdRunData"
            .DatasetList.Add(New LwdRunData(_repository, WellDefn, lwdParameters))
            populatedtable = "LWDServiceCrosstab"
            .DatasetList.Add(New LwdServiceCrosstab(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdTelemetry"
            .DatasetList.Add(New LwdTelemetry(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdTelemetryBattery"
            .DatasetList.Add(New LwdTelemetryBattery(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdTimeAnalysis"
            .DatasetList.Add(New LwdTimeAnalysis(_repository, WellDefn, lwdParameters))
            populatedtable = "LwdTool"
            .DatasetList.Add(New LwdTool(_repository, WellDefn, lwdParameters))
        End With

        'Lessons
        Dim LessonsCategories = New ReportCategory("Lessons")
        With LessonsCategories
            .DatasetList = New List(Of BaseClass)
            populatedtable = "LessonByCategory"
            .DatasetList.Add(New LessonByCategory(_repository, WellDefn))
            populatedtable = "LessonByFormation"
            .DatasetList.Add(New LessonByFormation(_repository, WellDefn))
        End With

        'Discussions
        Dim DiscussionsCategories = New ReportCategory("Discussions")
        With DiscussionsCategories
            populatedtable = "Discussions"
            .DatasetList = Me.CreateDiscussionDatasets().ToList()
        End With

        'Parameters
        Dim ParametersCategories = New ReportCategory("Parameters")
        With ParametersCategories
            .DatasetList = New List(Of BaseClass)
            populatedtable = "PrintDate"
            .DatasetList.Add(New PrintDate(_repository, WellDefn))
        End With

        'Last5Survey
        Dim Last5SurveyCategories = New ReportCategory("DGRLast5Survey")
        With Last5SurveyCategories
            .DatasetParameterList = last5SurveyDate
            .DatasetList = New List(Of BaseClass)
            populatedtable = "DGRLast5Survey"
            .DatasetList.Add(objDgrSurvey)
        End With

        'Last24Survey
        Dim Last24SurveyCategories = New ReportCategory("Last24Survey")
        With Last24SurveyCategories
            .DatasetParameterList = last24SurveyDate
            .DatasetList = New List(Of BaseClass)
            populatedtable = "Last24Survey"
            .DatasetList.Add(objDgr24Survey)
        End With

        'LessonLearn
        Dim LessonLearnCategories = New ReportCategory("DGRLesson")
        With LessonLearnCategories
            .DatasetParameterList = lessonLearnParameters
            .DatasetList = New List(Of BaseClass)
            populatedtable = "DGRLesson"
            .DatasetList.Add(objLessonLearn)
        End With

        ''Dim objLinkedDocumentMW As New LinkedDocumentsMultiWell(_repository)
        ''Dim objLessonLearnFormationMW As New LessonLearnFormationMultiWell(_repository)
        ''Dim objLessonLearnByCategoryCT As New LessonLearnByCategoryCrossTab(_repository)
        ''Dim objLessonLearnByFormationCT As New LessonLearnByFormationCrossTab(_repository)

        ''LessonLearnMultiWell
        'Dim LessonLearnMultiWellCategories = New ReportCategory("LessonLearned")
        'With LessonLearnMultiWellCategories
        '    .DatasetParameterList = lessonLearnMWParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LessonLearnedByCategory"
        '    .DatasetList.Add(New LessonLearnMultiWell(_repository)) ', lessonLearnMWParameters)) ', WellDefn)) 'objLessonLearnMW)

        '    populatedtable = "LessonLearnedByFormation"
        '    .DatasetList.Add(New LessonLearnFormationMultiWell(_repository)) ', lessonLearnMWParameters)) ', WellDefn)) 'objLessonLearnFormationMW)

        '    populatedtable = "LessonByCategoryCrosstab"
        '    .DatasetList.Add(New LessonLearnByCategoryCrossTab(_repository)) ', lessonLearnMWParameters)) ', WellDefn)) 'objLessonLearnByCategoryCT)

        '    populatedtable = "LessonByFormationCrosstab"
        '    .DatasetList.Add(New LessonLearnByFormationCrossTab(_repository)) ' )) 'objLessonLearnByFormationCT)
        'End With

        ' ''LinkedDocuments
        ''Dim LinkedDocumentsCategories = New ReportCategory("LinkedDocuments")
        ''With LinkedDocumentsCategories
        ''    '.DatasetParameterList = lessonLearnMWParameters
        ''    .DatasetList = New List(Of BaseClass)

        ''    populatedtable = "LinkedDocuments"
        ''    .DatasetList.Add(New LinkedDocumentsMultiWell(_repository)) 'objLinkedDocumentMW)
        ''End With

        ''MultiWell
        'Dim MultiWellsCategories = New ReportCategory("MultiWells")
        'With MultiWellsCategories
        '    .DatasetParameterList = lessonLearnMWParameters
        '    .DatasetList = New List(Of BaseClass)

        '    populatedtable = "CasingData"
        '    .DatasetList.Add(New CasingSummaryMultiWell(_repository)) 'objCasingDataMW)

        '    populatedtable = "FormationTops"
        '    .DatasetList.Add(New FormationTopsMultiWell(_repository)) 'objFormationTopsMW)
        'End With

        '------------------------------------------------------------------------------------------------
        'Skip Sementara untuk yang multi well
        '------------------------------------------------------------------------------------------------
        Dim MultiWellsCategories = New ReportCategory("MultiWells")
        If _repository.CurrentWell.WellDefn.CategoryTemplate = "Multiwells" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
            'MultiWell
            With MultiWellsCategories
                .DatasetParameterList = lessonLearnMWParameters
                .DatasetList = New List(Of BaseClass)

                populatedtable = "CasingData"
                .DatasetList.Add(New CasingSummaryMultiWell(_repository)) 'objCasingDataMW)

                populatedtable = "FormationTops"
                .DatasetList.Add(New FormationTopsMultiWell(_repository)) 'objFormationTopsMW)

                populatedtable = "BatchDrilling"
                .DatasetList.Add(New BatchDrillingCostMultiWells(_repository, WellDefn))
            End With
        End If

        '------------------------------------------------------------------------------------------------

        'FTiR
        Dim FTiRCategories = New ReportCategory("GeoMin")
        Dim reportParameter As New List(Of ReportParameter)
        With FTiRCategories
            '.DatasetParameterList = lessonLearnMWParameters

            'Dim pList As ReportParameter = Me.GetReportShowHide(_repository.CurrentHoleId)
            'reportParameter.Add(pList)

            '.ReportParameterList = reportParameter

            .DatasetList = New List(Of BaseClass)
            populatedtable = "FTiRBrittleness"
            .DatasetList.Add(New FTiRBrittleness(_repository))
            populatedtable = "FTiRMineralogy"
            .DatasetList.Add(New FTiRMineralogy(_repository))
            populatedtable = "FTiROrganic"
            .DatasetList.Add(New FTiROrganic(_repository))
            populatedtable = "FTiRReport"
            .DatasetList.Add(New FTiRReport(_repository))
            populatedtable = "FTiRThermalData"
            .DatasetList.Add(New FTIRThermalData(_repository))
        End With

        ''LessonLearnMultiWell
        'Dim LessonLearnMultiWellCategories = New ReportCategory("LessonLearned")
        'With LessonLearnMultiWellCategories
        '    .DatasetParameterList = lessonLearnMWParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LessonLearnedByCategory"
        '    .DatasetList.Add(New LessonLearnMultiWell(_repository)) 'objLessonLearnMW)

        '    populatedtable = "LessonLearnedByFormation"
        '    .DatasetList.Add(New LessonLearnFormationMultiWell(_repository)) 'objLessonLearnFormationMW)

        '    populatedtable = "LessonByCategoryCrosstab"
        '    .DatasetList.Add(New LessonLearnByCategoryCrossTab(_repository)) 'objLessonLearnByCategoryCT)

        '    populatedtable = "LessonByFormationCrosstab"
        '    .DatasetList.Add(New LessonLearnByFormationCrossTab(_repository)) 'objLessonLearnByFormationCT)

        '    ''populatedtable = "CasingSummary"
        '    ''.DatasetList.Add(objCasingSummaryMW)

        '    ''populatedtable = "CasingData"
        '    ''.DatasetList.Add(objCasingDataMW)
        'End With

        Dim LessonLearnMultiWellCategories = New ReportCategory("Lesson Learned")
        'LessonLearnMultiWell
        If _repository.CurrentWell.WellDefn.CategoryTemplate = "Lessons Learned" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
            With LessonLearnMultiWellCategories
                .DatasetParameterList = lessonLearnMWParameters
                .DatasetList = New List(Of BaseClass)
                populatedtable = "LessonByCategoryCrosstab"
                .DatasetList.Add(New LessonLearnByCategoryCrossTab(_repository)) 'objLessonLearnByCategoryCT)
                populatedtable = "LessonByFormationCrosstab"
                .DatasetList.Add(New LessonLearnByFormationCrossTab(_repository)) 'objLessonLearnByFormationCT)
                populatedtable = "LessonLearnedByCategory"
                .DatasetList.Add(New LessonLearnMultiWell(_repository)) 'objLessonLearnMW)
                populatedtable = "LessonLearnedByFormation"
                .DatasetList.Add(New LessonLearnFormationMultiWell(_repository)) 'objLessonLearnFormationMW)
            End With
        End If




        ''LinkedDocuments
        'Dim LinkedDocumentsCategories = New ReportCategory("LinkedDocuments")
        'With LinkedDocumentsCategories
        '    .DatasetParameterList = lessonLearnMWParameters
        '    .DatasetList = New List(Of BaseClass)

        '    populatedtable = "LinkedDocuments"
        '    .DatasetList.Add(New LinkedDocumentsMultiWell(_repository)) 'objLinkedDocumentMW)
        'End With


        Dim LinkedDocumentsCategories = New ReportCategory("LinkedDocuments")
        If _repository.CurrentWell.WellDefn.CategoryTemplate = "Document" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
            'LinkedDocuments
            With LinkedDocumentsCategories
                .DatasetParameterList = lessonLearnMWParameters
                .DatasetList = New List(Of BaseClass)

                populatedtable = "LinkedDocuments"
                .DatasetList.Add(New LinkedDocumentsMultiWell(_repository)) 'objLinkedDocumentMW)
            End With
        End If

        'PlatformSlot
        Dim PlatformSlotCategories = New ReportCategory("PlatformSlot")
        With PlatformSlotCategories
            .DatasetParameterList = platformSlot
            .DatasetList = New List(Of BaseClass)
            populatedtable = "PlatformSlotLocationDetail"
            .DatasetList.Add(New PlatformSlotLocationDetail(_repository, platformSlot))
        End With

        'Document
        Dim DocumentCategories = New ReportCategory("Document")
        With DocumentCategories
            .DatasetList = New List(Of BaseClass)
            populatedtable = "LinkedDocument"
            .DatasetList.Add(New LinkedDocument(_repository, WellDefn))
        End With

        'SurveyFiltered
        Dim TDCCategory = New ReportCategory("TDC")
        With TDCCategory
            .DatasetList = New List(Of BaseClass)
            populatedtable = "ActualCost"
            .DatasetList.Add(New ActualCost(_repository, WellDefn))
            populatedtable = "ActualDepth"
            .DatasetList.Add(New ActualDepth(_repository, WellDefn))
            populatedtable = "PlannedCost"
            .DatasetList.Add(New PlannedCost(_repository, WellDefn))
            populatedtable = "PlannedDepth"
            .DatasetList.Add(New PlannedDepth(_repository, WellDefn))
        End With

        'Date and Cost
        Dim DateCostCategory = New ReportCategory("DateAndCost")
        With DateCostCategory
            .DatasetList = New List(Of BaseClass)
           
            populatedtable = "NonBatchDrilling"
            .DatasetList.Add(New Non_Batch(_repository, WellDefn))
            populatedtable = "BatchDrillingPhase"
            .DatasetList.Add(New BatchDrillingPhase(_repository, WellDefn))
            populatedtable = "BatchDrillingRig"
            .DatasetList.Add(New BatchDrillingRig(_repository, WellDefn))
            populatedtable = "BatchDrillingCost"
            .DatasetList.Add(New BatchDrillingCost(_repository, WellDefn))
            populatedtable = "BatchDrillingDays"
            .DatasetList.Add(New BatchDrillingDays(_repository, WellDefn))

        End With


        ''YFC 20121010
        'Dim intIndex As Integer = 0
        ''Me.CategoryList = Nothing
        ''If Me.CategoryList Is Nothing Then

        ''Sorting
        Me.CategoryList = New List(Of ReportCategory)
        With Me.CategoryList
            .Add(CoringCategories)
            .Add(CuttingsDescriptionsCategory)
            .Add(DateCostCategory) '-- RWEB6 -- DateAndCost
            .Add(DetailsCategory)
            .Add(DGRCategory) '--12
            .Add(Last5SurveyCategories)
            .Add(LessonLearnCategories)

            .Add(DGRLWDToolCategory)
            .Add(DiscussionsCategories)
            .Add(DocumentCategories)
            .Add(FormationTopDefinedCategories)
            .Add(FormationTopsCategories)
            .Add(FTiRCategories)
            .Add(Last24SurveyCategories)
            .Add(LessonsCategories)
            .Add(LessonLearnMultiWellCategories)
            If _repository.CurrentWell.WellDefn.CategoryTemplate = "Document" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
                .Add(LinkedDocumentsCategories)
            End If
            .Add(LoggingWhileDrillingCategories)
            If _repository.CurrentWell.WellDefn.CategoryTemplate = "Multiwells" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
                .Add(MultiWellsCategories)
            End If
            .Add(ParametersCategories)
            .Add(PersonnelCategory)
            .Add(PlatformSlotCategories)
            .Add(RotarySWCCategories)
            .Add(SummariesCategory)
            .Add(SurveyDefinitiveCategory)
            .Add(SurveyFilteredCategory)
            .Add(SWCShotsCategory)
            .Add(TDCCategory)
            .Add(WirelineCategories)
            .Add(WirelinePressuresCategories)
            .Add(LWDCategories)
            .Add(WirelineSamplingCategories)
            .Add(WirelineTemperatureCategories)

            'a




            'Remark===============
            ''.Add(New ReportCategory("Details")) '--0
            '.Add(DetailsCategory)
            ''.Add(New ReportCategory("SurveyFiltered")) '--1
            '.Add(SurveyFilteredCategory)
            ' ''.Add(New ReportCategory("Cuttings Descriptions")) '--2
            '.Add(SurveyDefinitiveCategory)
            '.Add(CuttingsDescriptionsCategory)
            ' ''.Add(New ReportCategory("Summaries")) '--3
            '.Add(SummariesCategory)
            ' ''.Add(New ReportCategory("Personnel")) '--4
            '.Add(PersonnelCategory)
            ' ''.Add(New ReportCategory("SWC Shots")) '--5
            '.Add(SWCShotsCategory)
            ' ''.Add(New ReportCategory("Wireline")) '--6
            '.Add(WirelineCategories)
            ' ''.Add(New ReportCategory("Wireline Temperature")) '--7
            '.Add(WirelineTemperatureCategories)
            ' ''.Add(New ReportCategory("Wireline Pressures")) '--8
            '.Add(WirelinePressuresCategories)
            ' ''.Add(New ReportCategory("Wireline Sampling")) '--9
            '.Add(WirelineSamplingCategories)
            ' ''.Add(New ReportCategory("Rotary SWC")) '--10
            '.Add(RotarySWCCategories)
            ' ''.Add(New ReportCategory("Coring")) '--11
            '.Add(CoringCategories)
            '.Add(Me.DGRCategory) '--12
            ' ''.Add(New ReportCategory("Formation Tops")) '--13
            '.Add(DGRLWDToolCategory)
            '.Add(FormationTopsCategories)
            ' ''.Add(New ReportCategory("Logging While Drilling")) '--15
            '.Add(FormationTopDefinedCategories)
            '.Add(LoggingWhileDrillingCategories)
            ' ''.Add(New ReportCategory("Lessons")) '--16
            '.Add(LessonsCategories)
            ' ''.Add(New ReportCategory("Discussions")) '--17
            '.Add(DiscussionsCategories)
            ' ''.Add(New ReportCategory("Parameters")) '--18 
            '.Add(ParametersCategories)
            ' ''.Add(New ReportCategory("Last5Survey")) '--19
            '.Add(Last5SurveyCategories)
            '.Add(Last24SurveyCategories)
            ' ''Lesson Learn DGR
            '.Add(LessonLearnCategories)
            ' ''.Add(New ReportCategory("PlatformSlot")) '--20
            '.Add(PlatformSlotCategories)
            ' ''.Add(New ReportCategory("Document")) '--21
            '.Add(DocumentCategories)
            'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Multiwells" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
            '    .Add(MultiWellsCategories)
            'End If
            '' ''Lesson Learn Multi Well
            ''.Add(LessonLearnMultiWellCategories)
            'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Lessons Learned" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
            '    .Add(LessonLearnMultiWellCategories)
            'End If

            'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Document" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
            '    .Add(LinkedDocumentsCategories)
            'End If

            '.Add(FTiRCategories)
            '.Add(TDCCategory)
            'Remark===============


            '.Add(LWDCategories)
            '.Add(DateCostCategory) -- RWEB6 -- DateAndCost

            'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Lessons Learned" Then
            '    .Add(MultiWellsCategories)
            '    .Add(LessonLearnMultiWellCategories)
            '    .Add(LinkedDocumentsCategories)
            'End If
            '.Add(MultiWellsCategories)
            '.Add(LessonLearnMultiWellCategories)
            '' ''Linked Documents
            '.Add(LinkedDocumentsCategories)
            '.Add(FTiRCategories)
        End With

        ''YFC 20121010
        'Me.DGRCategory = New ReportCategory("Daily Geological Report")
        'With Me.DGRCategory
        '    .ISDGRCategory = True
        '    .DatasetParameterList = dailyGeologicalReportParameters
        '    .DatasetList = New List(Of BaseClass)
        '    'YFC Remark Sementara
        '    populatedtable = "DgrHeader"
        '    .DatasetList.Add(New DgrHeader(_repository, WellDefn, dailyGeologicalReportParameters, surveySummaryCache))
        '    populatedtable = "DgrOperationsSummary"
        '    .DatasetList.Add(New DgrOperationsSummary(_repository, WellDefn, dailyGeologicalReportParameters))

        '    populatedtable = "DgrLithologyIntervals"
        '    .DatasetList.Add(New DgrLithologyIntervals(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache))
        '    For intI As Integer = 0 To dtWellsite.Rows.Count - 1
        '        Dim wellSite As Integer = CInt(dtWellsite.Rows(intI)("UserSetID"))
        '        Dim wellSiteName As String = CStr(dtWellsite.Rows(intI)("UserSetName"))
        '        If wellSite <> 2 Then
        '            populatedtable = "DgrLithology" + wellSiteName.ToString()
        '            .DatasetList.Add(New DgrLithology(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache, wellSite, wellSiteName))
        '        End If
        '    Next

        '    'populatedtable = "DgrLithologyIntervals"
        '    '.DatasetList.Add(New DgrLithologyIntervals(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache))
        '    'populatedtable = "DgrLithologyIntervalsWellsite"
        '    '.DatasetList.Add(New DgrLithologyIntervalsWellsite(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache))
        '    populatedtable = "DgrFluorescence"
        '    .DatasetList.Add(New DgrFluorescence(_repository, WellDefn, dailyGeologicalReportParameters))
        '    populatedtable = "DgrGasSummary"
        '    .DatasetList.Add(New DgrGasSummary(_repository, WellDefn, dailyGeologicalReportParameters))

        '    'YFC Remark Sementara
        '    populatedtable = "DgrGasSummaryPeakOnly"
        '    .DatasetList.Add(New DgrGasSummaryPeakOnly(_repository, WellDefn, dailyGeologicalReportParameters))
        '    populatedtable = "DgrGasSummaryBackgroundOnly"
        '    .DatasetList.Add(New DgrGasSummaryBackgroundOnly(_repository, WellDefn, dailyGeologicalReportParameters))

        '    populatedtable = "DgrGasSummaryOther"
        '    .DatasetList.Add(New DgrGasSummaryOther(_repository, WellDefn, dailyGeologicalReportParameters))

        '    populatedtable = "DgrCalcimetry"
        '    .DatasetList.Add(New DgrCalcimetry(_repository, WellDefn, dailyGeologicalReportParameters))
        '    populatedtable = "DgrGeologists"
        '    .DatasetList.Add(New DgrGeologists(_repository, WellDefn, dailyGeologicalReportParameters))


        '    populatedtable = "DgrGeoMinBrittleness"
        '    .DatasetList.Add(New DGRFTIRBrittleness(_repository, WellDefn, dailyGeologicalReportParameters))

        '    populatedtable = "DgrGeoMinMineralogy"
        '    .DatasetList.Add(New DGRFTiRMineralogy(_repository, WellDefn, dailyGeologicalReportParameters))

        '    populatedtable = "DgrGeoMinOrganic"
        '    .DatasetList.Add(New DGRFTiROrganic(_repository, WellDefn, dailyGeologicalReportParameters))

        '    populatedtable = "DgrGeoMinThermal"
        '    .DatasetList.Add(New DGRFTIRThermal(_repository, WellDefn, dailyGeologicalReportParameters))

        '    populatedtable = "DgrBiostratigraphy"
        '    .DatasetList.Add(New DgrBiostratigraphy(_repository, WellDefn, dailyGeologicalReportParameters))

        'End With


        ''Me.DGRCategory = New ReportCategory("Daily Geological Report") With {
        ''    .ISDGRCategory = True,
        ''    .DatasetParameterList = dailyGeologicalReportParameters,
        ''    .DatasetList = New List(Of BaseClass) From {
        ''        New DgrHeader(_repository, WellDefn, dailyGeologicalReportParameters, surveySummaryCache),
        ''        New DgrOperationsSummary(_repository, WellDefn, dailyGeologicalReportParameters),
        ''        New DgrLithologyIntervals(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache),
        ''        New DgrFluorescence(_repository, WellDefn, dailyGeologicalReportParameters),
        ''        New DgrGasSummary(_repository, WellDefn, dailyGeologicalReportParameters),
        ''        New DgrCalcimetry(_repository, WellDefn, dailyGeologicalReportParameters),
        ''        New DgrGeologists(_repository, WellDefn, dailyGeologicalReportParameters)
        ''        }
        ''}

        ''Details
        'Dim DetailsCategory = New ReportCategory("Details")
        'With DetailsCategory
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LocationDetail"
        '    .DatasetList.Add(New LocationDetail(_repository, WellDefn))
        '    populatedtable = "BottomHoleLocation"
        '    .DatasetList.Add(New BottomHoleLocation(_repository, WellDefn))
        '    populatedtable = "Target"
        '    .DatasetList.Add(New Target(_repository, WellDefn))
        '    populatedtable = "WellDiary"
        '    .DatasetList.Add(New WellDiary(_repository, WellDefn))
        '    populatedtable = "WellDailyOperations"
        '    .DatasetList.Add(New WellDailyOperations(_repository, WellDefn))
        '    populatedtable = "GasSummary"
        '    .DatasetList.Add(New GasSummary(_repository, WellDefn, getGasSummaryParameters()))
        '    populatedtable = "Well_HydrocarbonShows"
        '    .DatasetList.Add(New Well_HydrocarbonShows(_repository, WellDefn))
        '    populatedtable = "WellWaterBasedMud"
        '    .DatasetList.Add(New WellWaterBasedMud(_repository, WellDefn))
        '    populatedtable = "WellOilBasedMud"
        '    .DatasetList.Add(New WellOilBasedMud(_repository, WellDefn))
        '    populatedtable = "LithologyIntervals"
        '    .DatasetList.Add(New LithologyIntervals(_repository, WellDefn))
        '    populatedtable = "SurveyDetail"
        '    .DatasetList.Add(New SurveyDetail(_repository, WellDefn))
        '    populatedtable = "bitRecordCache"
        '    .DatasetList.Add(bitRecordCache)

        '    populatedtable = "DrillingData"
        '    .DatasetList.Add(New DrillingData(_repository, WellDefn))
        'End With


        ''SurveyFiltered
        'Dim SurveyFilteredCategory = New ReportCategory("SurveyFiltered")
        'With SurveyFilteredCategory
        '    .DatasetParameterList = surverParamenters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "SurveyHeader"
        '    .DatasetList.Add(New SurveyHeader(_repository, WellDefn, surverParamenters))
        '    populatedtable = "SurveyDetails"
        '    .DatasetList.Add(New SurveyDetails(_repository, WellDefn, surverParamenters))
        'End With


        ''SurveyDefinitive YFC 20160317
        'Dim SurveyDefinitiveCategory = New ReportCategory("SurveyDefinitive")
        'With SurveyDefinitiveCategory
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "SurveyDefinitiveHeader"
        '    .DatasetList.Add(New SurveyDHeader(_repository, WellDefn))
        '    populatedtable = "SurveyDefinitiveDetails"
        '    .DatasetList.Add(New SurveyDDetails(_repository, WellDefn))
        'End With


        ''DGR LWD
        'Dim DGRLWDToolCategory = New ReportCategory("DGR LWD Tool")
        'With DGRLWDToolCategory
        '    .DatasetParameterList = dailyGeologicalReportForLWDParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "DGRLWDTool"
        '    .DatasetList.Add(New DgrLwdTool(_repository, WellDefn, dailyGeologicalReportForLWDParameters))

        'End With


        ''Cuttings Descriptions
        'Dim CuttingsDescriptionsCategory = New ReportCategory("Cuttings Descriptions")
        'With CuttingsDescriptionsCategory
        '    '.DatasetParameterList = lessonLearnMWParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "CuttingsDescriptions"
        '    .DatasetList.Add(New CuttingsDescriptions(_repository)) ', WellDefn)) ', lessonLearnMWParameters))
        'End With

        ''Summaries
        'Dim SummariesCategory = New ReportCategory("Summaries")
        'With SummariesCategory
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "ParticipatingInterests"
        '    .DatasetList.Add(New ParticipatingInterests(_repository, WellDefn))
        '    populatedtable = "PrimaryDates"
        '    .DatasetList.Add(New PrimaryDates(_repository, WellDefn))
        '    populatedtable = "WellSectionDates"
        '    .DatasetList.Add(New WellSectionDates(_repository, WellDefn))
        '    populatedtable = "WellStatus"
        '    .DatasetList.Add(New WellStatus(_repository, WellDefn))
        '    populatedtable = "CasingSummary"
        '    .DatasetList.Add(New CasingSummary(_repository, WellDefn))
        '    populatedtable = "HoleSummary"
        '    .DatasetList.Add(New HoleSummary(_repository, WellDefn))
        '    populatedtable = "WellCompletionDetails"
        '    .DatasetList.Add(New WellCompletionDetails(_repository, WellDefn))
        '    populatedtable = "FormationTopsSummary"
        '    .DatasetList.Add(New FormationTopsSummary(_repository, WellDefn))
        '    populatedtable = "SummaryTemperatureData"
        '    .DatasetList.Add(New SummaryTemperatureData(_repository, WellDefn))
        '    populatedtable = "SideWallCoreShotSummary"
        '    .DatasetList.Add(New SideWallCoreShotSummary(_repository, WellDefn))
        '    populatedtable = "RotaryCoringSummary"
        '    .DatasetList.Add(New RotaryCoringSummary(_repository, WellDefn))
        '    populatedtable = "LWDSummary"
        '    .DatasetList.Add(New LWDSummary(_repository, WellDefn))
        '    populatedtable = "CoringSummary"
        '    .DatasetList.Add(New CoringSummary(_repository, WellDefn))
        '    populatedtable = "GeologicalSummary"
        '    .DatasetList.Add(New GeologicalSummary(_repository, WellDefn))
        '    populatedtable = "DrillingSummary"
        '    .DatasetList.Add(New DrillingSummary(_repository, WellDefn))
        '    populatedtable = "surveySummaryCache"
        '    .DatasetList.Add(surveySummaryCache)
        'End With

        ''Personnel
        'Dim PersonnelCategory = New ReportCategory("Personnel")
        'With PersonnelCategory
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "PersonnelSummary"
        '    .DatasetList.Add(New PersonnelSummary(_repository, WellDefn))
        '    populatedtable = "Geologist"
        '    .DatasetList.Add(New Geologist(_repository, WellDefn))
        '    populatedtable = "Well Geologist"
        '    .DatasetList.Add(New WellGeologist(_repository, WellDefn))
        'End With

        ''SWC Shots
        'Dim SWCShotsCategory = New ReportCategory("SWC Shots")
        'With SWCShotsCategory
        '    .DatasetParameterList = swcParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "SwcHeaderData"
        '    .DatasetList.Add(New SwcHeaderData(_repository, WellDefn, swcParameters))
        '    populatedtable = "SwcTotalsData"
        '    .DatasetList.Add(New SwcTotalsData(_repository, WellDefn, swcParameters))
        '    populatedtable = "SwcShotData"
        '    .DatasetList.Add(New SwcShotData(_repository, WellDefn, swcParameters))
        '    populatedtable = "SwcShotRemarks"
        '    .DatasetList.Add(New SwcShotRemarks(_repository, WellDefn, swcParameters))
        '    populatedtable = "SwcShotDescription"
        '    .DatasetList.Add(New SwcShotDescription(_repository, WellDefn, swcParameters))
        'End With

        'Dim WirelineCategories = New ReportCategory("Wireline")
        'With WirelineCategories
        '    .DatasetParameterList = wirelineParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "WirelineWellData"
        '    .DatasetList.Add(New WirelineWellData(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineOperationsData"
        '    .DatasetList.Add(New WirelineOperationsData(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineCasingData"
        '    .DatasetList.Add(New WirelineCasingData(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineWaterBasedMud"
        '    .DatasetList.Add(New WirelineWaterBasedMud(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineOilBasedMud"
        '    .DatasetList.Add(New WirelineOilBasedMud(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineRunSummaryData"
        '    .DatasetList.Add(New WirelineRunSummaryData(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineLogingCrossTab"
        '    .DatasetList.Add(New WirelineLogingCrossTab(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineLogingDetailCrossTab"
        '    .DatasetList.Add(New WirelineLogingDetailCrossTab(_repository, WellDefn, wirelineParameters))
        'End With

        ''Wireline Temperature
        'Dim WirelineTemperatureCategories = New ReportCategory("Wireline Temperature")
        'With WirelineTemperatureCategories
        '    .DatasetParameterList = geothermalGradientParamenters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "GeothermalGradient"
        '    .DatasetList.Add(New GeothermalGradient(_repository, WellDefn, geothermalGradientParamenters))
        '    populatedtable = "GeothermalGradientNormalize"
        '    .DatasetList.Add(New GeothermalGradientNormalize(_repository, WellDefn, geothermalGradientParamenters))
        '    populatedtable = "GeothermalGradientCorrection"
        '    .DatasetList.Add(New GeothermalGradientCorrection(_repository, WellDefn, geothermalGradientParamenters))
        '    populatedtable = "WirelineHornerHeader"
        '    .DatasetList.Add(New WirelineHornerHeader(_repository, WellDefn, geothermalGradientParamenters))
        '    populatedtable = "WirelineHornerDetail"
        '    .DatasetList.Add(New WirelineHornerDetail(_repository, WellDefn, geothermalGradientParamenters))
        '    populatedtable = "WirelineHornerSummary"
        '    .DatasetList.Add(New WirelineHornerSummary(_repository, WellDefn, geothermalGradientParamenters))
        'End With

        ''Wireline Pressures
        'Dim WirelinePressuresCategories = New ReportCategory("Wireline Pressures")
        'With WirelinePressuresCategories
        '    .DatasetParameterList = wirelinePressureParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "WirelinePressureRunData"
        '    .DatasetList.Add(New WirelinePressureRunData(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelinePressureToolData"
        '    .DatasetList.Add(New WirelinePressureToolData(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelinePressureData"
        '    .DatasetList.Add(New WirelinePressureData(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelinePressureCrosstab"
        '    .DatasetList.Add(New WirelinePressureCrosstab(_repository, WellDefn, wirelinePressureParameters))
        'End With

        ''Wireline Pressures
        'Dim LWDCategories = New ReportCategory("LWD Pressures")
        'With LWDCategories
        '    .DatasetParameterList = lwdPressureParamenters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LWDPressureData"
        '    .DatasetList.Add(New LWDPressureData(_repository, WellDefn, lwdPressureParamenters))
        'End With

        ''Wireline Sampling
        'Dim WirelineSamplingCategories = New ReportCategory("Wireline Sampling")
        'With WirelineSamplingCategories
        '    .DatasetParameterList = wirelinePressureParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "WirelineSampleHeader"
        '    .DatasetList.Add(New WirelineSampleHeader(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelineSampleGeneral"
        '    .DatasetList.Add(New WirelineSampleGeneral(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelineSampleHydrocarbonGas"
        '    .DatasetList.Add(New WirelineSampleHydrocarbonGas(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelineSampleHydrocarbonFluid"
        '    .DatasetList.Add(New WirelineSampleHydrocarbonFluid(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelineSampleFluid"
        '    .DatasetList.Add(New WirelineSampleFluid(_repository, WellDefn, wirelinePressureParameters))
        'End With

        ''Rotary SWC
        'Dim RotarySWCCategories = New ReportCategory("Rotary SWC")
        'With RotarySWCCategories
        '    .DatasetParameterList = rotarySidewallParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "RotarySwcHeader"
        '    .DatasetList.Add(New RotarySwcHeader(_repository, WellDefn, rotarySidewallParameters))
        '    populatedtable = "RotarySwcData"
        '    .DatasetList.Add(New RotarySwcData(_repository, WellDefn, rotarySidewallParameters))
        '    populatedtable = "RotarySwcDescription"
        '    .DatasetList.Add(New RotarySwcDescription(_repository, WellDefn, rotarySidewallParameters))
        'End With

        ''Coring
        'Dim CoringCategories = New ReportCategory("Coring")
        'With CoringCategories
        '    .DatasetParameterList = coringParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "CoringHeader"
        '    .DatasetList.Add(New CoringHeader(_repository, WellDefn, coringParameters))
        '    populatedtable = "CoringDescription"
        '    .DatasetList.Add(New CoringDescription(_repository, WellDefn, coringParameters))
        'End With

        ''Formation Tops
        'Dim FormationTopsCategories = New ReportCategory("Formation Tops")
        'With FormationTopsCategories
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "FormationHeader"
        '    .DatasetList.Add(New FormationHeader(_repository, WellDefn))
        '    populatedtable = "FormationTops"
        '    .DatasetList.Add(New FormationTops(_repository, WellDefn))
        '    populatedtable = "FormationTopsFiltered"
        '    .DatasetList.Add(New FormationTopsFiltered(_repository, WellDefn, getUserSetParameters))
        'End With

        ''Formation Top Defined
        'Dim FormationTopDefinedCategories = New ReportCategory("Formation Top Defined")
        'With FormationTopDefinedCategories
        '    .DatasetParameterList = getUserSetParameters()
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "FormationTopsFilteredDf"
        '    .DatasetList.Add(New FormationTopsFilteredDf(_repository, WellDefn, getUserSetParameters))

        '    populatedtable = "Lithology"
        '    .DatasetList.Add(New FormationTopsDefinedLithologyIntervals(_repository, WellDefn, getUserSetParameters, dtWellsite, bitRecordCache))

        '    'populatedtable = "DgrLithologyIntervals"
        '    '.DatasetList.Add(New DgrLithologyIntervals(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache))
        '    'For intI As Integer = 0 To dtWellsite.Rows.Count - 1
        '    '    Dim wellSite As Integer = CInt(dtWellsite.Rows(intI)("UserSetID"))
        '    '    Dim wellSiteName As String = CStr(dtWellsite.Rows(intI)("UserSetName"))
        '    '    If wellSite <> 2 Then
        '    '        populatedtable = "DgrLithology" + wellSiteName.ToString()
        '    '        .DatasetList.Add(New DgrLithology(_repository, WellDefn, dailyGeologicalReportParameters, bitRecordCache, wellSite, wellSiteName))
        '    '    End If
        '    'Next
        'End With

        ''Logging While Drilling
        'Dim LoggingWhileDrillingCategories = New ReportCategory("Logging While Drilling")
        'With LoggingWhileDrillingCategories
        '    .DatasetParameterList = lwdParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LwdRunData"
        '    .DatasetList.Add(New LwdRunData(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdHoleData"
        '    .DatasetList.Add(New LwdHoleData(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdDrillingData"
        '    .DatasetList.Add(New LwdDrillingData(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdBitData"
        '    .DatasetList.Add(New LwdBitData(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdMudDataWaterBased"
        '    .DatasetList.Add(New LwdMudDataWaterBased(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdMudDataOilBased"
        '    .DatasetList.Add(New LwdMudDataOilBased(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdTelemetry"
        '    .DatasetList.Add(New LwdTelemetry(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdTelemetryBattery"
        '    .DatasetList.Add(New LwdTelemetryBattery(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdTool"
        '    .DatasetList.Add(New LwdTool(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdDataAcquisition"
        '    .DatasetList.Add(New LwdDataAcquisition(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdOperations"
        '    .DatasetList.Add(New LwdOperations(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdTimeAnalysis"
        '    .DatasetList.Add(New LwdTimeAnalysis(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LWDCrosstab"
        '    .DatasetList.Add(New LWDCrosstab(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LWDServiceCrosstab"
        '    .DatasetList.Add(New LwdServiceCrosstab(_repository, WellDefn, lwdParameters))
        'End With

        ''Lessons
        'Dim LessonsCategories = New ReportCategory("Lessons")
        'With LessonsCategories
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LessonByFormation"
        '    .DatasetList.Add(New LessonByFormation(_repository, WellDefn))
        '    populatedtable = "LessonByCategory"
        '    .DatasetList.Add(New LessonByCategory(_repository, WellDefn))
        'End With

        ''Discussions
        'Dim DiscussionsCategories = New ReportCategory("Discussions")
        'With DiscussionsCategories
        '    populatedtable = "Discussions"
        '    .DatasetList = Me.CreateDiscussionDatasets().ToList()
        'End With

        ''Parameters
        'Dim ParametersCategories = New ReportCategory("Parameters")
        'With ParametersCategories
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "PrintDate"
        '    .DatasetList.Add(New PrintDate(_repository, WellDefn))
        'End With

        ''Last5Survey
        'Dim Last5SurveyCategories = New ReportCategory("DGRLast5Survey")
        'With Last5SurveyCategories
        '    .DatasetParameterList = last5SurveyDate
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "DGRLast5Survey"
        '    .DatasetList.Add(objDgrSurvey)
        'End With

        ''Last24Survey
        'Dim Last24SurveyCategories = New ReportCategory("Last24Survey")
        'With Last24SurveyCategories
        '    .DatasetParameterList = last24SurveyDate
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "Last24Survey"
        '    .DatasetList.Add(objDgr24Survey)
        'End With

        ''LessonLearn
        'Dim LessonLearnCategories = New ReportCategory("DGRLesson")
        'With LessonLearnCategories
        '    .DatasetParameterList = lessonLearnParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "DGRLesson"
        '    .DatasetList.Add(objLessonLearn)
        'End With

        ' ''Dim objLinkedDocumentMW As New LinkedDocumentsMultiWell(_repository)
        ' ''Dim objLessonLearnFormationMW As New LessonLearnFormationMultiWell(_repository)
        ' ''Dim objLessonLearnByCategoryCT As New LessonLearnByCategoryCrossTab(_repository)
        ' ''Dim objLessonLearnByFormationCT As New LessonLearnByFormationCrossTab(_repository)

        ' ''LessonLearnMultiWell
        ''Dim LessonLearnMultiWellCategories = New ReportCategory("LessonLearned")
        ''With LessonLearnMultiWellCategories
        ''    .DatasetParameterList = lessonLearnMWParameters
        ''    .DatasetList = New List(Of BaseClass)
        ''    populatedtable = "LessonLearnedByCategory"
        ''    .DatasetList.Add(New LessonLearnMultiWell(_repository)) ', lessonLearnMWParameters)) ', WellDefn)) 'objLessonLearnMW)

        ''    populatedtable = "LessonLearnedByFormation"
        ''    .DatasetList.Add(New LessonLearnFormationMultiWell(_repository)) ', lessonLearnMWParameters)) ', WellDefn)) 'objLessonLearnFormationMW)

        ''    populatedtable = "LessonByCategoryCrosstab"
        ''    .DatasetList.Add(New LessonLearnByCategoryCrossTab(_repository)) ', lessonLearnMWParameters)) ', WellDefn)) 'objLessonLearnByCategoryCT)

        ''    populatedtable = "LessonByFormationCrosstab"
        ''    .DatasetList.Add(New LessonLearnByFormationCrossTab(_repository)) ' )) 'objLessonLearnByFormationCT)
        ''End With

        '' ''LinkedDocuments
        ' ''Dim LinkedDocumentsCategories = New ReportCategory("LinkedDocuments")
        ' ''With LinkedDocumentsCategories
        ' ''    '.DatasetParameterList = lessonLearnMWParameters
        ' ''    .DatasetList = New List(Of BaseClass)

        ' ''    populatedtable = "LinkedDocuments"
        ' ''    .DatasetList.Add(New LinkedDocumentsMultiWell(_repository)) 'objLinkedDocumentMW)
        ' ''End With

        ' ''MultiWell
        ''Dim MultiWellsCategories = New ReportCategory("MultiWells")
        ''With MultiWellsCategories
        ''    .DatasetParameterList = lessonLearnMWParameters
        ''    .DatasetList = New List(Of BaseClass)

        ''    populatedtable = "CasingData"
        ''    .DatasetList.Add(New CasingSummaryMultiWell(_repository)) 'objCasingDataMW)

        ''    populatedtable = "FormationTops"
        ''    .DatasetList.Add(New FormationTopsMultiWell(_repository)) 'objFormationTopsMW)
        ''End With

        ''------------------------------------------------------------------------------------------------
        ''Skip Sementara untuk yang multi well
        ''------------------------------------------------------------------------------------------------
        'Dim MultiWellsCategories = New ReportCategory("MultiWells")
        'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Multiwells" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
        '    'MultiWell
        '    With MultiWellsCategories
        '        .DatasetParameterList = lessonLearnMWParameters
        '        .DatasetList = New List(Of BaseClass)

        '        populatedtable = "CasingData"
        '        .DatasetList.Add(New CasingSummaryMultiWell(_repository)) 'objCasingDataMW)

        '        populatedtable = "FormationTops"
        '        .DatasetList.Add(New FormationTopsMultiWell(_repository)) 'objFormationTopsMW)
        '    End With
        'End If

        ''------------------------------------------------------------------------------------------------

        ''FTiR
        'Dim FTiRCategories = New ReportCategory("GeoMin")
        'Dim reportParameter As New List(Of ReportParameter)
        'With FTiRCategories
        '    '.DatasetParameterList = lessonLearnMWParameters

        '    'Dim pList As ReportParameter = Me.GetReportShowHide(_repository.CurrentHoleId)
        '    'reportParameter.Add(pList)

        '    '.ReportParameterList = reportParameter

        '    .DatasetList = New List(Of BaseClass)

        '    populatedtable = "FTiRReport"
        '    .DatasetList.Add(New FTiRReport(_repository))

        '    populatedtable = "FTiRMineralogy"
        '    .DatasetList.Add(New FTiRMineralogy(_repository))

        '    populatedtable = "FTiROrganic"
        '    .DatasetList.Add(New FTiROrganic(_repository))

        '    populatedtable = "FTiRBrittleness"
        '    .DatasetList.Add(New FTiRBrittleness(_repository))

        '    populatedtable = "FTiRThermalData"
        '    .DatasetList.Add(New FTIRThermalData(_repository))

        'End With

        ' ''LessonLearnMultiWell
        ''Dim LessonLearnMultiWellCategories = New ReportCategory("LessonLearned")
        ''With LessonLearnMultiWellCategories
        ''    .DatasetParameterList = lessonLearnMWParameters
        ''    .DatasetList = New List(Of BaseClass)
        ''    populatedtable = "LessonLearnedByCategory"
        ''    .DatasetList.Add(New LessonLearnMultiWell(_repository)) 'objLessonLearnMW)

        ''    populatedtable = "LessonLearnedByFormation"
        ''    .DatasetList.Add(New LessonLearnFormationMultiWell(_repository)) 'objLessonLearnFormationMW)

        ''    populatedtable = "LessonByCategoryCrosstab"
        ''    .DatasetList.Add(New LessonLearnByCategoryCrossTab(_repository)) 'objLessonLearnByCategoryCT)

        ''    populatedtable = "LessonByFormationCrosstab"
        ''    .DatasetList.Add(New LessonLearnByFormationCrossTab(_repository)) 'objLessonLearnByFormationCT)

        ''    ''populatedtable = "CasingSummary"
        ''    ''.DatasetList.Add(objCasingSummaryMW)

        ''    ''populatedtable = "CasingData"
        ''    ''.DatasetList.Add(objCasingDataMW)
        ''End With

        'Dim LessonLearnMultiWellCategories = New ReportCategory("LessonLearned")
        ''LessonLearnMultiWell
        'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Lessons Learned" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
        '    With LessonLearnMultiWellCategories
        '        .DatasetParameterList = lessonLearnMWParameters
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "LessonLearnedByCategory"
        '        .DatasetList.Add(New LessonLearnMultiWell(_repository)) 'objLessonLearnMW)

        '        populatedtable = "LessonLearnedByFormation"
        '        .DatasetList.Add(New LessonLearnFormationMultiWell(_repository)) 'objLessonLearnFormationMW)

        '        populatedtable = "LessonByCategoryCrosstab"
        '        .DatasetList.Add(New LessonLearnByCategoryCrossTab(_repository)) 'objLessonLearnByCategoryCT)

        '        populatedtable = "LessonByFormationCrosstab"
        '        .DatasetList.Add(New LessonLearnByFormationCrossTab(_repository)) 'objLessonLearnByFormationCT)
        '    End With
        'End If




        ' ''LinkedDocuments
        ''Dim LinkedDocumentsCategories = New ReportCategory("LinkedDocuments")
        ''With LinkedDocumentsCategories
        ''    .DatasetParameterList = lessonLearnMWParameters
        ''    .DatasetList = New List(Of BaseClass)

        ''    populatedtable = "LinkedDocuments"
        ''    .DatasetList.Add(New LinkedDocumentsMultiWell(_repository)) 'objLinkedDocumentMW)
        ''End With


        'Dim LinkedDocumentsCategories = New ReportCategory("LinkedDocuments")
        'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Document" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
        '    'LinkedDocuments
        '    With LinkedDocumentsCategories
        '        .DatasetParameterList = lessonLearnMWParameters
        '        .DatasetList = New List(Of BaseClass)

        '        populatedtable = "LinkedDocuments"
        '        .DatasetList.Add(New LinkedDocumentsMultiWell(_repository)) 'objLinkedDocumentMW)
        '    End With
        'End If

        ''PlatformSlot
        'Dim PlatformSlotCategories = New ReportCategory("PlatformSlot")
        'With PlatformSlotCategories
        '    .DatasetParameterList = platformSlot
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "PlatformSlotLocationDetail"
        '    .DatasetList.Add(New PlatformSlotLocationDetail(_repository, platformSlot))
        'End With

        ''Document
        'Dim DocumentCategories = New ReportCategory("Document")
        'With DocumentCategories
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LinkedDocument"
        '    .DatasetList.Add(New LinkedDocument(_repository, WellDefn))
        'End With

        ''SurveyFiltered
        'Dim TDCCategory = New ReportCategory("TDC")
        'With TDCCategory
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "PlannedDepth"
        '    .DatasetList.Add(New PlannedDepth(_repository, WellDefn))
        '    populatedtable = "ActualDepth"
        '    .DatasetList.Add(New ActualDepth(_repository, WellDefn))
        '    populatedtable = "PlannedCost"
        '    .DatasetList.Add(New PlannedCost(_repository, WellDefn))
        '    populatedtable = "ActualCost"
        '    .DatasetList.Add(New ActualCost(_repository, WellDefn))
        'End With

        ''Date and Cost
        'Dim DateCostCategory = New ReportCategory("DateAndCost")
        'With DateCostCategory
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "NonBatchDrilling"
        '    .DatasetList.Add(New Non_Batch(_repository, WellDefn))
        '    populatedtable = "BatchDrillingPhase"
        '    .DatasetList.Add(New BatchDrillingPhase(_repository, WellDefn))
        '    populatedtable = "BatchDrillingRig"
        '    .DatasetList.Add(New BatchDrillingRig(_repository, WellDefn))
        '    populatedtable = "BatchDrillingCost"
        '    .DatasetList.Add(New BatchDrillingCost(_repository, WellDefn))
        '    populatedtable = "BatchDrillingDays"
        '    .DatasetList.Add(New BatchDrillingDays(_repository, WellDefn))
        'End With


        ' ''YFC 20121010
        ''Dim intIndex As Integer = 0
        ' ''Me.CategoryList = Nothing
        ' ''If Me.CategoryList Is Nothing Then
        'Me.CategoryList = New List(Of ReportCategory)
        'With Me.CategoryList
        '    .Add(CoringCategories)
        '    .Add(CuttingsDescriptionsCategory)
        '    .Add(DGRCategory)
        '    .Add(DateCostCategory)
        '    .Add(DetailsCategory)
        '    .Add(DGRLWDToolCategory)
        '    .Add(Last5SurveyCategories)
        '    .Add(LessonLearnCategories)
        '    .Add(DiscussionsCategories)
        '    .Add(DocumentCategories)
        '    .Add(FormationTopDefinedCategories)
        '    .Add(FormationTopsCategories)
        '    .Add(FTiRCategories)
        '    .Add(Last24SurveyCategories)
        '    If _repository.CurrentWell.WellDefn.CategoryTemplate = "Lessons Learned" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
        '        .Add(LessonLearnMultiWellCategories)
        '    End If
        '    .Add(LessonsCategories)
        '    If _repository.CurrentWell.WellDefn.CategoryTemplate = "Document" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
        '        .Add(LinkedDocumentsCategories)
        '    End If
        '    .Add(LoggingWhileDrillingCategories)
        '    .Add(LWDCategories)
        '    If _repository.CurrentWell.WellDefn.CategoryTemplate = "Multiwells" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
        '        .Add(MultiWellsCategories)
        '    End If
        '    .Add(ParametersCategories)
        '    .Add(PersonnelCategory)
        '    .Add(PlatformSlotCategories)
        '    .Add(RotarySWCCategories)
        '    .Add(SummariesCategory)
        '    .Add(SurveyDefinitiveCategory)
        '    .Add(SurveyFilteredCategory)
        '    .Add(SWCShotsCategory)
        '    .Add(TDCCategory)
        '    .Add(WirelineCategories)
        '    .Add(WirelinePressuresCategories)
        '    .Add(WirelineSamplingCategories)
        '    .Add(WirelineTemperatureCategories)




        '    ''Remark YFC20230905 === Sort By Name Dataset ============
        '    ''.Add(New ReportCategory("Details")) '--0
        '    '.Add(DetailsCategory)
        '    ''.Add(New ReportCategory("SurveyFiltered")) '--1
        '    '.Add(SurveyFilteredCategory)
        '    ' ''.Add(New ReportCategory("Cuttings Descriptions")) '--2
        '    '.Add(SurveyDefinitiveCategory)
        '    '.Add(CuttingsDescriptionsCategory)
        '    ' ''.Add(New ReportCategory("Summaries")) '--3
        '    '.Add(SummariesCategory)
        '    ' ''.Add(New ReportCategory("Personnel")) '--4
        '    '.Add(PersonnelCategory)
        '    ' ''.Add(New ReportCategory("SWC Shots")) '--5
        '    '.Add(SWCShotsCategory)
        '    ' ''.Add(New ReportCategory("Wireline")) '--6
        '    '.Add(WirelineCategories)
        '    ' ''.Add(New ReportCategory("Wireline Temperature")) '--7
        '    '.Add(WirelineTemperatureCategories)
        '    ' ''.Add(New ReportCategory("Wireline Pressures")) '--8
        '    '.Add(WirelinePressuresCategories)
        '    ' ''.Add(New ReportCategory("Wireline Sampling")) '--9
        '    '.Add(WirelineSamplingCategories)
        '    ' ''.Add(New ReportCategory("Rotary SWC")) '--10
        '    '.Add(RotarySWCCategories)
        '    ' ''.Add(New ReportCategory("Coring")) '--11
        '    '.Add(CoringCategories)
        '    '.Add(Me.DGRCategory) '--12
        '    ' ''.Add(New ReportCategory("Formation Tops")) '--13
        '    '.Add(DGRLWDToolCategory)
        '    '.Add(FormationTopsCategories)
        '    ' ''.Add(New ReportCategory("Logging While Drilling")) '--15
        '    '.Add(FormationTopDefinedCategories)
        '    '.Add(LoggingWhileDrillingCategories)
        '    ' ''.Add(New ReportCategory("Lessons")) '--16
        '    '.Add(LessonsCategories)
        '    ' ''.Add(New ReportCategory("Discussions")) '--17
        '    '.Add(DiscussionsCategories)
        '    ' ''.Add(New ReportCategory("Parameters")) '--18 
        '    '.Add(ParametersCategories)
        '    ' ''.Add(New ReportCategory("Last5Survey")) '--19
        '    '.Add(Last5SurveyCategories)
        '    '.Add(Last24SurveyCategories)
        '    ' ''Lesson Learn DGR
        '    '.Add(LessonLearnCategories)
        '    ' ''.Add(New ReportCategory("PlatformSlot")) '--20
        '    '.Add(PlatformSlotCategories)
        '    ' ''.Add(New ReportCategory("Document")) '--21
        '    '.Add(DocumentCategories)
        '    'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Multiwells" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
        '    '    .Add(MultiWellsCategories)
        '    'End If
        '    '' ''Lesson Learn Multi Well
        '    ''.Add(LessonLearnMultiWellCategories)
        '    'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Lessons Learned" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
        '    '    .Add(LessonLearnMultiWellCategories)
        '    'End If

        '    'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Document" Or _repository.CurrentWell.WellDefn.CategoryTemplate Is Nothing Then
        '    '    .Add(LinkedDocumentsCategories)
        '    'End If

        '    '.Add(FTiRCategories)
        '    '.Add(TDCCategory)
        '    '.Add(LWDCategories)
        '    '.Add(DateCostCategory)
        '    ''Remark YFC20230905 === Sort By Name Dataset ============

        '    'If _repository.CurrentWell.WellDefn.CategoryTemplate = "Lessons Learned" Then
        '    '    .Add(MultiWellsCategories)
        '    '    .Add(LessonLearnMultiWellCategories)
        '    '    .Add(LinkedDocumentsCategories)
        '    'End If
        '    '.Add(MultiWellsCategories)
        '    '.Add(LessonLearnMultiWellCategories)
        '    '' ''Linked Documents
        '    '.Add(LinkedDocumentsCategories)
        '    '.Add(FTiRCategories)
        'End With


        ' ''YFC 20121010
        ''Dim intIndex As Integer = 0
        ' ''Me.CategoryList = Nothing
        ' ''If Me.CategoryList Is Nothing Then
        'Me.CategoryList = New List(Of ReportCategory)
        'With Me.CategoryList
        '    '.Add(New ReportCategory("Details")) '--0
        '    .Add(DetailsCategory)
        '    '.Add(New ReportCategory("SurveyFiltered")) '--1
        '    .Add(SurveyFilteredCategory)
        '    ''.Add(New ReportCategory("Cuttings Descriptions")) '--2
        '    .Add(SurveyDefinitiveCategory)
        '    .Add(CuttingsDescriptionsCategory)
        '    ''.Add(New ReportCategory("Summaries")) '--3
        '    .Add(SummariesCategory)
        '    ''.Add(New ReportCategory("Personnel")) '--4
        '    .Add(PersonnelCategory)
        '    ''.Add(New ReportCategory("SWC Shots")) '--5
        '    .Add(SWCShotsCategory)
        '    ''.Add(New ReportCategory("Wireline")) '--6
        '    .Add(WirelineCategories)
        '    ''.Add(New ReportCategory("Wireline Temperature")) '--7
        '    .Add(WirelineTemperatureCategories)
        '    ''.Add(New ReportCategory("Wireline Pressures")) '--8
        '    .Add(WirelinePressuresCategories)
        '    ''.Add(New ReportCategory("Wireline Sampling")) '--9
        '    .Add(WirelineSamplingCategories)
        '    ''.Add(New ReportCategory("Rotary SWC")) '--10
        '    .Add(RotarySWCCategories)
        '    ''.Add(New ReportCategory("Coring")) '--11
        '    .Add(CoringCategories)
        '    .Add(Me.DGRCategory) '--12
        '    ''.Add(New ReportCategory("Formation Tops")) '--13
        '    .Add(DGRLWDToolCategory)
        '    .Add(FormationTopsCategories)
        '    ''.Add(New ReportCategory("Logging While Drilling")) '--15
        '    .Add(FormationTopDefinedCategories)
        '    .Add(LoggingWhileDrillingCategories)
        '    ''.Add(New ReportCategory("Lessons")) '--16
        '    .Add(LessonsCategories)
        '    ''.Add(New ReportCategory("Discussions")) '--17
        '    .Add(DiscussionsCategories)
        '    ''.Add(New ReportCategory("Parameters")) '--18 
        '    .Add(ParametersCategories)
        '    ''.Add(New ReportCategory("Last5Survey")) '--19
        '    .Add(Last5SurveyCategories)
        '    .Add(Last24SurveyCategories)
        '    ''Lesson Learn DGR
        '    .Add(LessonLearnCategories)
        '    ''.Add(New ReportCategory("PlatformSlot")) '--20
        '    .Add(PlatformSlotCategories)
        '    ''.Add(New ReportCategory("Document")) '--21
        '    .Add(DocumentCategories)
        '    ' ''Lesson Learn Multi Well
        '    .Add(MultiWellsCategories)
        '    .Add(LessonLearnMultiWellCategories)
        '    ' ''Linked Documents
        '    .Add(LinkedDocumentsCategories)
        '    .Add(FTiRCategories)
        '    .Add(TDCCategory)
        'End With

        ''YFC 20121010
        'Dim intIndex As Integer = 0
        'Me.CategoryList = New List(Of ReportCategory)
        'With Me.CategoryList
        '    .Add(New ReportCategory("Details")) '--0
        '    .Add(New ReportCategory("SurveyFiltered")) '--1
        '    .Add(New ReportCategory("Cuttings Descriptions")) '--2
        '    .Add(New ReportCategory("Summaries")) '--3
        '    .Add(New ReportCategory("Personnel")) '--4
        '    .Add(New ReportCategory("SWC Shots")) '--5
        '    .Add(New ReportCategory("Wireline")) '--6
        '    .Add(New ReportCategory("Wireline Temperature")) '--7
        '    .Add(New ReportCategory("Wireline Pressures")) '--8
        '    .Add(New ReportCategory("Wireline Sampling")) '--9
        '    .Add(New ReportCategory("Rotary SWC")) '--10
        '    .Add(New ReportCategory("Coring")) '--11
        '    .Add(Me.DGRCategory) '--12
        '    .Add(New ReportCategory("Formation Tops")) '--13
        '    .Add(New ReportCategory("Logging While Drilling")) '--14
        '    .Add(New ReportCategory("Lessons")) '--15
        '    .Add(New ReportCategory("Discussions")) '--16
        '    .Add(New ReportCategory("Parameters")) '--17 
        '    .Add(New ReportCategory("Last5Survey")) '--18
        '    .Add(New ReportCategory("PlatformSlot")) '--19
        '    .Add(New ReportCategory("Document")) '--20
        'End With

        ''Details
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LocationDetail"
        '    .DatasetList.Add(New LocationDetail(_repository, WellDefn))
        '    populatedtable = "BottomHoleLocation"
        '    .DatasetList.Add(New BottomHoleLocation(_repository, WellDefn))
        '    populatedtable = "WellDiary"
        '    .DatasetList.Add(New WellDiary(_repository, WellDefn))
        '    populatedtable = "WellDailyOperations"
        '    .DatasetList.Add(New WellDailyOperations(_repository, WellDefn))
        '    populatedtable = "GasSummary"
        '    .DatasetList.Add(New GasSummary(_repository, WellDefn, getGasSummaryParameters()))
        '    populatedtable = "Well_HydrocarbonShows"
        '    .DatasetList.Add(New Well_HydrocarbonShows(_repository, WellDefn))
        '    populatedtable = "WellWaterBasedMud"
        '    .DatasetList.Add(New WellWaterBasedMud(_repository, WellDefn))
        '    populatedtable = "WellOilBasedMud"
        '    .DatasetList.Add(New WellOilBasedMud(_repository, WellDefn))
        '    populatedtable = "LithologyIntervals"
        '    .DatasetList.Add(New LithologyIntervals(_repository, WellDefn))
        '    populatedtable = "SurveyDetail"
        '    .DatasetList.Add(New SurveyDetail(_repository, WellDefn))
        '    populatedtable = "bitRecordCache"
        '    .DatasetList.Add(bitRecordCache)
        'End With

        'intIndex += 1
        ''SurveyFiltered
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = surverParamenters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "SurveyHeader"
        '    .DatasetList.Add(New SurveyHeader(_repository, WellDefn, surverParamenters))
        '    populatedtable = "SurveyDetails"
        '    .DatasetList.Add(New SurveyDetails(_repository, WellDefn, surverParamenters))
        'End With

        'intIndex += 1
        ''Cuttings Descriptions
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "CuttingsDescriptions"
        '    .DatasetList.Add(New CuttingsDescriptions(_repository, WellDefn))
        'End With

        'intIndex += 1
        ''Summaries
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "ParticipatingInterests"
        '    .DatasetList.Add(New ParticipatingInterests(_repository, WellDefn))
        '    populatedtable = "PrimaryDates"
        '    .DatasetList.Add(New PrimaryDates(_repository, WellDefn))
        '    populatedtable = "WellSectionDates"
        '    .DatasetList.Add(New WellSectionDates(_repository, WellDefn))
        '    populatedtable = "WellStatus"
        '    .DatasetList.Add(New WellStatus(_repository, WellDefn))
        '    populatedtable = "CasingSummary"
        '    .DatasetList.Add(New CasingSummary(_repository, WellDefn))
        '    populatedtable = "HoleSummary"
        '    .DatasetList.Add(New HoleSummary(_repository, WellDefn))
        '    populatedtable = "WellCompletionDetails"
        '    .DatasetList.Add(New WellCompletionDetails(_repository, WellDefn))
        '    populatedtable = "FormationTopsSummary"
        '    .DatasetList.Add(New FormationTopsSummary(_repository, WellDefn))
        '    populatedtable = "SummaryTemperatureData"
        '    .DatasetList.Add(New SummaryTemperatureData(_repository, WellDefn))
        '    populatedtable = "SideWallCoreShotSummary"
        '    .DatasetList.Add(New SideWallCoreShotSummary(_repository, WellDefn))
        '    populatedtable = "RotaryCoringSummary"
        '    .DatasetList.Add(New RotaryCoringSummary(_repository, WellDefn))
        '    populatedtable = "LWDSummary"
        '    .DatasetList.Add(New LWDSummary(_repository, WellDefn))
        '    populatedtable = "CoringSummary"
        '    .DatasetList.Add(New CoringSummary(_repository, WellDefn))
        '    populatedtable = "GeologicalSummary"
        '    .DatasetList.Add(New GeologicalSummary(_repository, WellDefn))
        '    populatedtable = "DrillingSummary"
        '    .DatasetList.Add(New DrillingSummary(_repository, WellDefn))
        '    populatedtable = "surveySummaryCache"
        '    .DatasetList.Add(surveySummaryCache)
        'End With

        'intIndex += 1
        ''Personnel
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "PersonnelSummary"
        '    .DatasetList.Add(New PersonnelSummary(_repository, WellDefn))
        '    populatedtable = "Geologist"
        '    .DatasetList.Add(New Geologist(_repository, WellDefn))
        'End With

        'intIndex += 1
        ''SWC Shots
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = swcParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "SwcHeaderData"
        '    .DatasetList.Add(New SwcHeaderData(_repository, WellDefn, swcParameters))
        '    populatedtable = "SwcTotalsData"
        '    .DatasetList.Add(New SwcTotalsData(_repository, WellDefn, swcParameters))
        '    populatedtable = "SwcShotData"
        '    .DatasetList.Add(New SwcShotData(_repository, WellDefn, swcParameters))
        '    populatedtable = "SwcShotRemarks"
        '    .DatasetList.Add(New SwcShotRemarks(_repository, WellDefn, swcParameters))
        '    populatedtable = "SwcShotDescription"
        '    .DatasetList.Add(New SwcShotDescription(_repository, WellDefn, swcParameters))
        'End With

        'intIndex += 1
        ''Wireline
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = wirelineParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "WirelineWellData"
        '    .DatasetList.Add(New WirelineWellData(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineOperationsData"
        '    .DatasetList.Add(New WirelineOperationsData(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineCasingData"
        '    .DatasetList.Add(New WirelineCasingData(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineWaterBasedMud"
        '    .DatasetList.Add(New WirelineWaterBasedMud(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineOilBasedMud"
        '    .DatasetList.Add(New WirelineOilBasedMud(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineRunSummaryData"
        '    .DatasetList.Add(New WirelineRunSummaryData(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineLogingCrossTab"
        '    .DatasetList.Add(New WirelineLogingCrossTab(_repository, WellDefn, wirelineParameters))
        '    populatedtable = "WirelineLogingDetailCrossTab"
        '    .DatasetList.Add(New WirelineLogingDetailCrossTab(_repository, WellDefn, wirelineParameters))
        'End With

        'intIndex += 1
        ''Wireline Temperature
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = geothermalGradientParamenters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "GeothermalGradient"
        '    .DatasetList.Add(New GeothermalGradient(_repository, WellDefn, geothermalGradientParamenters))
        '    populatedtable = "WirelineHornerHeader"
        '    .DatasetList.Add(New WirelineHornerHeader(_repository, WellDefn, geothermalGradientParamenters))
        '    populatedtable = "WirelineHornerDetail"
        '    .DatasetList.Add(New WirelineHornerDetail(_repository, WellDefn, geothermalGradientParamenters))
        'End With

        'intIndex += 1
        ''Wireline Pressures
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = wirelinePressureParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "WirelinePressureRunData"
        '    .DatasetList.Add(New WirelinePressureRunData(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelinePressureToolData"
        '    .DatasetList.Add(New WirelinePressureToolData(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelinePressureData"
        '    .DatasetList.Add(New WirelinePressureData(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelinePressureCrosstab"
        '    .DatasetList.Add(New WirelinePressureCrosstab(_repository, WellDefn, wirelinePressureParameters))
        'End With

        'intIndex += 1
        ''Wireline Sampling
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = wirelinePressureParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "WirelineSampleHeader"
        '    .DatasetList.Add(New WirelineSampleHeader(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelineSampleGeneral"
        '    .DatasetList.Add(New WirelineSampleGeneral(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelineSampleHydrocarbonGas"
        '    .DatasetList.Add(New WirelineSampleHydrocarbonGas(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelineSampleHydrocarbonFluid"
        '    .DatasetList.Add(New WirelineSampleHydrocarbonFluid(_repository, WellDefn, wirelinePressureParameters))
        '    populatedtable = "WirelineSampleFluid"
        '    .DatasetList.Add(New WirelineSampleFluid(_repository, WellDefn, wirelinePressureParameters))
        'End With

        'intIndex += 1
        ''Rotary SWC
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = rotarySidewallParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "RotarySwcHeader"
        '    .DatasetList.Add(New RotarySwcHeader(_repository, WellDefn, rotarySidewallParameters))
        '    populatedtable = "RotarySwcData"
        '    .DatasetList.Add(New RotarySwcData(_repository, WellDefn, rotarySidewallParameters))
        '    populatedtable = "RotarySwcDescription"
        '    .DatasetList.Add(New RotarySwcDescription(_repository, WellDefn, rotarySidewallParameters))
        'End With

        'intIndex += 1
        ''Coring
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = coringParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "CoringHeader"
        '    .DatasetList.Add(New CoringHeader(_repository, WellDefn, coringParameters))
        '    populatedtable = "CoringDescription"
        '    .DatasetList.Add(New CoringDescription(_repository, WellDefn, coringParameters))
        'End With

        ''ditambah 2 karena add DGR Tidak perlu ditambah index lagi
        'intIndex += 2
        ''Formation Tops
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "FormationHeader"
        '    .DatasetList.Add(New FormationHeader(_repository, WellDefn))
        '    populatedtable = "FormationTops"
        '    .DatasetList.Add(New FormationTops(_repository, WellDefn))
        '    populatedtable = "FormationTopsFiltered"
        '    .DatasetList.Add(New FormationTopsFiltered(_repository, WellDefn, getUserSetParameters))
        'End With

        'intIndex += 1
        ''Logging While Drilling
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = lwdParameters
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LwdRunData"
        '    .DatasetList.Add(New LwdRunData(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdHoleData"
        '    .DatasetList.Add(New LwdHoleData(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdDrillingData"
        '    .DatasetList.Add(New LwdDrillingData(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdBitData"
        '    .DatasetList.Add(New LwdBitData(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdMudDataWaterBased"
        '    .DatasetList.Add(New LwdMudDataWaterBased(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdMudDataOilBased"
        '    .DatasetList.Add(New LwdMudDataOilBased(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdTelemetry"
        '    .DatasetList.Add(New LwdTelemetry(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdTelemetryBattery"
        '    .DatasetList.Add(New LwdTelemetryBattery(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdTool"
        '    .DatasetList.Add(New LwdTool(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdDataAcquisition"
        '    .DatasetList.Add(New LwdDataAcquisition(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdOperations"
        '    .DatasetList.Add(New LwdOperations(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LwdTimeAnalysis"
        '    .DatasetList.Add(New LwdTimeAnalysis(_repository, WellDefn, lwdParameters))
        '    populatedtable = "LWDCrosstab"
        '    .DatasetList.Add(New LWDCrosstab(_repository, WellDefn, lwdParameters))
        'End With

        'intIndex += 1
        ''Lessons
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LessonByFormation"
        '    .DatasetList.Add(New LessonByFormation(_repository, WellDefn))
        '    populatedtable = "LessonByCategory"
        '    .DatasetList.Add(New LessonByCategory(_repository, WellDefn))
        'End With

        'intIndex += 1
        ''Discussions
        'With Me.CategoryList.Item(intIndex)
        '    populatedtable = "Discussions"
        '    .DatasetList = Me.CreateDiscussionDatasets().ToList()
        'End With

        'intIndex += 1
        ''Parameters
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "PrintDate"
        '    .DatasetList.Add(New PrintDate(_repository, WellDefn))
        'End With

        'intIndex += 1
        ''Last5Survey
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = last5SurveyDate
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "Last5Survey"
        '    .DatasetList.Add(objDgrSurvey)
        'End With

        'intIndex += 1
        ''PlatformSlot
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetParameterList = platformSlot
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "PlatformSlotLocationDetail"
        '    .DatasetList.Add(New PlatformSlotLocationDetail(_repository, platformSlot))
        'End With

        'intIndex += 1
        ''Document
        'With Me.CategoryList.Item(intIndex)
        '    .DatasetList = New List(Of BaseClass)
        '    populatedtable = "LinkedDocument"
        '    .DatasetList.Add(New LinkedDocument(_repository, WellDefn))
        'End With



        'With Me.CategoryList
        '    .Add(New ReportCategory("Details"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "LocationDetail"
        '        .DatasetList.Add(New LocationDetail(_repository, WellDefn))
        '        populatedtable = "BottomHoleLocation"
        '        .DatasetList.Add(New BottomHoleLocation(_repository, WellDefn))
        '        populatedtable = "WellDiary"
        '        .DatasetList.Add(New WellDiary(_repository, WellDefn))
        '        populatedtable = "WellDailyOperations"
        '        .DatasetList.Add(New WellDailyOperations(_repository, WellDefn))
        '        populatedtable = "GasSummary"
        '        .DatasetList.Add(New GasSummary(_repository, WellDefn, getGasSummaryParameters()))
        '        populatedtable = "Well_HydrocarbonShows"
        '        .DatasetList.Add(New Well_HydrocarbonShows(_repository, WellDefn))
        '        populatedtable = "WellWaterBasedMud"
        '        .DatasetList.Add(New WellWaterBasedMud(_repository, WellDefn))
        '        populatedtable = "WellOilBasedMud"
        '        .DatasetList.Add(New WellOilBasedMud(_repository, WellDefn))
        '        populatedtable = "LithologyIntervals"
        '        .DatasetList.Add(New LithologyIntervals(_repository, WellDefn))
        '        populatedtable = "SurveyDetail"
        '        .DatasetList.Add(New SurveyDetail(_repository, WellDefn))
        '        populatedtable = "bitRecordCache"
        '        .DatasetList.Add(bitRecordCache)
        '    End With


        '    .Add(New ReportCategory("SurveyFiltered"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = surverParamenters
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "SurveyHeader"
        '        .DatasetList.Add(New SurveyHeader(_repository, WellDefn, surverParamenters))
        '        populatedtable = "SurveyDetails"
        '        .DatasetList.Add(New SurveyDetails(_repository, WellDefn, surverParamenters))
        '    End With

        '    .Add(New ReportCategory("Cuttings Descriptions"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "CuttingsDescriptions"
        '        .DatasetList.Add(New CuttingsDescriptions(_repository, WellDefn))
        '    End With

        '    .Add(New ReportCategory("Summaries"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "ParticipatingInterests"
        '        .DatasetList.Add(New ParticipatingInterests(_repository, WellDefn))
        '        populatedtable = "PrimaryDates"
        '        .DatasetList.Add(New PrimaryDates(_repository, WellDefn))
        '        populatedtable = "WellSectionDates"
        '        .DatasetList.Add(New WellSectionDates(_repository, WellDefn))
        '        populatedtable = "WellStatus"
        '        .DatasetList.Add(New WellStatus(_repository, WellDefn))
        '        populatedtable = "CasingSummary"
        '        .DatasetList.Add(New CasingSummary(_repository, WellDefn))
        '        populatedtable = "HoleSummary"
        '        .DatasetList.Add(New HoleSummary(_repository, WellDefn))
        '        populatedtable = "WellCompletionDetails"
        '        .DatasetList.Add(New WellCompletionDetails(_repository, WellDefn))
        '        populatedtable = "FormationTopsSummary"
        '        .DatasetList.Add(New FormationTopsSummary(_repository, WellDefn))
        '        populatedtable = "SummaryTemperatureData"
        '        .DatasetList.Add(New SummaryTemperatureData(_repository, WellDefn))
        '        populatedtable = "SideWallCoreShotSummary"
        '        .DatasetList.Add(New SideWallCoreShotSummary(_repository, WellDefn))
        '        populatedtable = "RotaryCoringSummary"
        '        .DatasetList.Add(New RotaryCoringSummary(_repository, WellDefn))
        '        populatedtable = "LWDSummary"
        '        .DatasetList.Add(New LWDSummary(_repository, WellDefn))
        '        populatedtable = "CoringSummary"
        '        .DatasetList.Add(New CoringSummary(_repository, WellDefn))
        '        populatedtable = "GeologicalSummary"
        '        .DatasetList.Add(New GeologicalSummary(_repository, WellDefn))
        '        populatedtable = "DrillingSummary"
        '        .DatasetList.Add(New DrillingSummary(_repository, WellDefn))
        '        populatedtable = "surveySummaryCache"
        '        .DatasetList.Add(surveySummaryCache)
        '    End With

        '    .Add(New ReportCategory("Personnel"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "PersonnelSummary"
        '        .DatasetList.Add(New PersonnelSummary(_repository, WellDefn))
        '        populatedtable = "Geologist"
        '        .DatasetList.Add(New Geologist(_repository, WellDefn))
        '    End With

        '    .Add(New ReportCategory("SWC Shots"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = swcParameters
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "SwcHeaderData"
        '        .DatasetList.Add(New SwcHeaderData(_repository, WellDefn, swcParameters))
        '        populatedtable = "SwcTotalsData"
        '        .DatasetList.Add(New SwcTotalsData(_repository, WellDefn, swcParameters))
        '        populatedtable = "SwcShotData"
        '        .DatasetList.Add(New SwcShotData(_repository, WellDefn, swcParameters))
        '        populatedtable = "SwcShotRemarks"
        '        .DatasetList.Add(New SwcShotRemarks(_repository, WellDefn, swcParameters))
        '        populatedtable = "SwcShotDescription"
        '        .DatasetList.Add(New SwcShotDescription(_repository, WellDefn, swcParameters))
        '    End With

        '    .Add(New ReportCategory("Wireline"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = wirelineParameters
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "WirelineWellData"
        '        .DatasetList.Add(New WirelineWellData(_repository, WellDefn, wirelineParameters))
        '        populatedtable = "WirelineOperationsData"
        '        .DatasetList.Add(New WirelineOperationsData(_repository, WellDefn, wirelineParameters))
        '        populatedtable = "WirelineCasingData"
        '        .DatasetList.Add(New WirelineCasingData(_repository, WellDefn, wirelineParameters))
        '        populatedtable = "WirelineWaterBasedMud"
        '        .DatasetList.Add(New WirelineWaterBasedMud(_repository, WellDefn, wirelineParameters))
        '        populatedtable = "WirelineOilBasedMud"
        '        .DatasetList.Add(New WirelineOilBasedMud(_repository, WellDefn, wirelineParameters))
        '        populatedtable = "WirelineRunSummaryData"
        '        .DatasetList.Add(New WirelineRunSummaryData(_repository, WellDefn, wirelineParameters))
        '        populatedtable = "WirelineLogingCrossTab"
        '        .DatasetList.Add(New WirelineLogingCrossTab(_repository, WellDefn, wirelineParameters))
        '        populatedtable = "WirelineLogingDetailCrossTab"
        '        .DatasetList.Add(New WirelineLogingDetailCrossTab(_repository, WellDefn, wirelineParameters))
        '    End With

        '    .Add(New ReportCategory("Wireline Temperature"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = geothermalGradientParamenters
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "GeothermalGradient"
        '        .DatasetList.Add(New GeothermalGradient(_repository, WellDefn, geothermalGradientParamenters))
        '        populatedtable = "WirelineHornerHeader"
        '        .DatasetList.Add(New WirelineHornerHeader(_repository, WellDefn, geothermalGradientParamenters))
        '        populatedtable = "WirelineHornerDetail"
        '        .DatasetList.Add(New WirelineHornerDetail(_repository, WellDefn, geothermalGradientParamenters))
        '    End With

        '    .Add(New ReportCategory("Wireline Pressures"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = wirelinePressureParameters
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "WirelinePressureRunData"
        '        .DatasetList.Add(New WirelinePressureRunData(_repository, WellDefn, wirelinePressureParameters))
        '        populatedtable = "WirelinePressureToolData"
        '        .DatasetList.Add(New WirelinePressureToolData(_repository, WellDefn, wirelinePressureParameters))
        '        populatedtable = "WirelinePressureData"
        '        .DatasetList.Add(New WirelinePressureData(_repository, WellDefn, wirelinePressureParameters))
        '        populatedtable = "WirelinePressureCrosstab"
        '        .DatasetList.Add(New WirelinePressureCrosstab(_repository, WellDefn, wirelinePressureParameters))
        '    End With

        '    .Add(New ReportCategory("Wireline Sampling"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = wirelinePressureParameters
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "WirelineSampleHeader"
        '        .DatasetList.Add(New WirelineSampleHeader(_repository, WellDefn, wirelinePressureParameters))
        '        populatedtable = "WirelineSampleGeneral"
        '        .DatasetList.Add(New WirelineSampleGeneral(_repository, WellDefn, wirelinePressureParameters))
        '        populatedtable = "WirelineSampleHydrocarbonGas"
        '        .DatasetList.Add(New WirelineSampleHydrocarbonGas(_repository, WellDefn, wirelinePressureParameters))
        '        populatedtable = "WirelineSampleHydrocarbonFluid"
        '        .DatasetList.Add(New WirelineSampleHydrocarbonFluid(_repository, WellDefn, wirelinePressureParameters))
        '        populatedtable = "WirelineSampleFluid"
        '        .DatasetList.Add(New WirelineSampleFluid(_repository, WellDefn, wirelinePressureParameters))
        '    End With

        '    .Add(New ReportCategory("Rotary SWC"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = rotarySidewallParameters
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "RotarySwcHeader"
        '        .DatasetList.Add(New RotarySwcHeader(_repository, WellDefn, rotarySidewallParameters))
        '        populatedtable = "RotarySwcData"
        '        .DatasetList.Add(New RotarySwcData(_repository, WellDefn, rotarySidewallParameters))
        '        populatedtable = "RotarySwcDescription"
        '        .DatasetList.Add(New RotarySwcDescription(_repository, WellDefn, rotarySidewallParameters))
        '    End With

        '    .Add(New ReportCategory("Coring"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = coringParameters
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "CoringHeader"
        '        .DatasetList.Add(New CoringHeader(_repository, WellDefn, coringParameters))
        '        populatedtable = "CoringDescription"
        '        .DatasetList.Add(New CoringDescription(_repository, WellDefn, coringParameters))
        '    End With

        '    '.Add(Me.DGRCategory)

        '    .Add(New ReportCategory("Formation Tops"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "FormationHeader"
        '        .DatasetList.Add(New FormationHeader(_repository, WellDefn))
        '        populatedtable = "FormationTops"
        '        .DatasetList.Add(New FormationTops(_repository, WellDefn))
        '        populatedtable = "FormationTopsFiltered"
        '        .DatasetList.Add(New FormationTopsFiltered(_repository, WellDefn, getUserSetParameters))
        '    End With

        '    .Add(New ReportCategory("Logging While Drilling"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = lwdParameters
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "LwdRunData"
        '        .DatasetList.Add(New LwdRunData(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdHoleData"
        '        .DatasetList.Add(New LwdHoleData(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdDrillingData"
        '        .DatasetList.Add(New LwdDrillingData(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdBitData"
        '        .DatasetList.Add(New LwdBitData(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdMudDataWaterBased"
        '        .DatasetList.Add(New LwdMudDataWaterBased(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdMudDataOilBased"
        '        .DatasetList.Add(New LwdMudDataOilBased(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdTelemetry"
        '        .DatasetList.Add(New LwdTelemetry(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdTelemetryBattery"
        '        .DatasetList.Add(New LwdTelemetryBattery(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdTool"
        '        .DatasetList.Add(New LwdTool(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdDataAcquisition"
        '        .DatasetList.Add(New LwdDataAcquisition(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdOperations"
        '        .DatasetList.Add(New LwdOperations(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LwdTimeAnalysis"
        '        .DatasetList.Add(New LwdTimeAnalysis(_repository, WellDefn, lwdParameters))
        '        populatedtable = "LWDCrosstab"
        '        .DatasetList.Add(New LWDCrosstab(_repository, WellDefn, lwdParameters))
        '    End With

        '    .Add(New ReportCategory("Lessons"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "LessonByFormation"
        '        .DatasetList.Add(New LessonByFormation(_repository, WellDefn))
        '        populatedtable = "LessonByCategory"
        '        .DatasetList.Add(New LessonByCategory(_repository, WellDefn))
        '    End With

        '    .Add(New ReportCategory("Discussions"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        populatedtable = "Discussions"
        '        .DatasetList = Me.CreateDiscussionDatasets().ToList()
        '    End With

        '    .Add(New ReportCategory("Parameters"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "PrintDate"
        '        .DatasetList.Add(New PrintDate(_repository, WellDefn))
        '    End With

        '    .Add(New ReportCategory("Last5Survey"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = last5SurveyDate
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "Last5Survey"
        '        .DatasetList.Add(objDgrSurvey)
        '    End With

        '    .Add(New ReportCategory("PlatformSlot"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetParameterList = platformSlot
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "PlatformSlotLocationDetail"
        '        .DatasetList.Add(New PlatformSlotLocationDetail(_repository, platformSlot))
        '    End With

        '    .Add(New ReportCategory("Document"))
        '    With Me.CategoryList.Item(Me.CategoryList.Count - 1)
        '        .DatasetList = New List(Of BaseClass)
        '        populatedtable = "LinkedDocument"
        '        .DatasetList.Add(New LinkedDocument(_repository, WellDefn))
        '    End With

        'End With

        '        Me.CategoryList = New List(Of ReportCategory) From {
        '            New ReportCategory("Details") With {
        '                .DatasetList = New List(Of BaseClass) From {
        '                    New LocationDetail(_repository, WellDefn),
        '                    New BottomHoleLocation(_repository, WellDefn),
        '                    New WellDiary(_repository, WellDefn),
        '                    New WellDailyOperations(_repository, WellDefn),
        '                    New GasSummary(_repository, WellDefn, getGasSummaryParameters()),
        '                    New Well_HydrocarbonShows(_repository, WellDefn),
        '                    New WellWaterBasedMud(_repository, WellDefn),
        '                    New WellOilBasedMud(_repository, WellDefn),
        '                    New LithologyIntervals(_repository, WellDefn),
        '                    New SurveyDetail(_repository, WellDefn),
        '                    bitRecordCache
        '                }
        '            },
        '            New ReportCategory("SurveyFiltered") With {
        '                .DatasetParameterList = surverParamenters,
        '                .DatasetList = New List(Of BaseClass) From {
        '                    New SurveyHeader(_repository, WellDefn, surverParamenters),
        '                    New SurveyDetails(_repository, WellDefn, surverParamenters)
        '                }
        '            },
        '            New ReportCategory("Cuttings Descriptions") With {
        '                .DatasetList = New List(Of BaseClass) From {
        '                    New CuttingsDescriptions(_repository, WellDefn)
        '                }
        '            },
        '            New ReportCategory("Summaries") With {
        '                .DatasetList = New List(Of BaseClass) From {
        '                    New ParticipatingInterests(_repository, WellDefn),
        '                    New PrimaryDates(_repository, WellDefn),
        '                    New WellSectionDates(_repository, WellDefn),
        '                    New WellStatus(_repository, WellDefn),
        '                    New CasingSummary(_repository, WellDefn),
        '                    New HoleSummary(_repository, WellDefn),
        '                    New WellCompletionDetails(_repository, WellDefn),
        '                    New FormationTopsSummary(_repository, WellDefn),
        '                    New SummaryTemperatureData(_repository, WellDefn),
        '                    New SideWallCoreShotSummary(_repository, WellDefn),
        '                    New RotaryCoringSummary(_repository, WellDefn),
        '                    New LWDSummary(_repository, WellDefn),
        '                    New CoringSummary(_repository, WellDefn),
        '                    New GeologicalSummary(_repository, WellDefn),
        '                    New DrillingSummary(_repository, WellDefn),
        '                    surveySummaryCache
        '                }
        '            },
        '            New ReportCategory("Personnel") With {
        '                .DatasetList = New List(Of BaseClass) From {
        '                    New PersonnelSummary(_repository, WellDefn),
        '                    New Geologist(_repository, WellDefn)
        '                }
        '            },
        '            New ReportCategory("SWC Shots") With {
        '                .DatasetParameterList = swcParameters,
        '                .DatasetList = New List(Of BaseClass) From {
        '                    New SwcHeaderData(_repository, WellDefn, swcParameters),
        '                    New SwcTotalsData(_repository, WellDefn, swcParameters),
        '                    New SwcShotData(_repository, WellDefn, swcParameters),
        '                    New SwcShotRemarks(_repository, WellDefn, swcParameters),
        '                    New SwcShotDescription(_repository, WellDefn, swcParameters)
        '                }
        '            },
        '            New ReportCategory("Wireline") With {
        '                .DatasetParameterList = wirelineParameters,
        '                .DatasetList = New List(Of BaseClass) From {
        '                    New WirelineWellData(_repository, WellDefn, wirelineParameters),
        '                    New WirelineOperationsData(_repository, WellDefn, wirelineParameters),
        '                    New WirelineCasingData(_repository, WellDefn, wirelineParameters),
        '                    New WirelineWaterBasedMud(_repository, WellDefn, wirelineParameters),
        '                    New WirelineOilBasedMud(_repository, WellDefn, wirelineParameters),
        '                    New WirelineRunSummaryData(_repository, WellDefn, wirelineParameters),
        '                    New WirelineLogingCrossTab(_repository, WellDefn, wirelineParameters),
        '                    New WirelineLogingDetailCrossTab(_repository, WellDefn, wirelineParameters)
        '                }
        '            },
        '            New ReportCategory("Wireline Temperature") With {
        '                .DatasetParameterList = geothermalGradientParamenters,
        '                .DatasetList = New List(Of BaseClass) From {
        '                    New GeothermalGradient(_repository, WellDefn, geothermalGradientParamenters),
        '                    New WirelineHornerHeader(_repository, WellDefn, geothermalGradientParamenters),
        '                    New WirelineHornerDetail(_repository, WellDefn, geothermalGradientParamenters)
        '                }
        '            },
        '            New ReportCategory("Wireline Pressures") With {
        '                .DatasetParameterList = wirelinePressureParameters,
        '        .DatasetList = New List(Of BaseClass) From {
        '            New WirelinePressureRunData(_repository, WellDefn, wirelinePressureParameters),
        '            New WirelinePressureToolData(_repository, WellDefn, wirelinePressureParameters),
        '            New WirelinePressureData(_repository, WellDefn, wirelinePressureParameters),
        '            New WirelinePressureCrosstab(_repository, WellDefn, wirelinePressureParameters)
        '}
        '            },
        '            New ReportCategory("Wireline Sampling") With {
        '                .DatasetParameterList = wirelinePressureParameters,
        '        .DatasetList = New List(Of BaseClass) From {
        '            New WirelineSampleHeader(_repository, WellDefn, wirelinePressureParameters),
        '            New WirelineSampleGeneral(_repository, WellDefn, wirelinePressureParameters),
        '            New WirelineSampleHydrocarbonGas(_repository, WellDefn, wirelinePressureParameters),
        '            New WirelineSampleHydrocarbonFluid(_repository, WellDefn, wirelinePressureParameters),
        '            New WirelineSampleFluid(_repository, WellDefn, wirelinePressureParameters)
        '}
        '            },
        '            New ReportCategory("Rotary SWC") With {
        '                .DatasetParameterList = rotarySidewallParameters,
        '        .DatasetList = New List(Of BaseClass) From {
        '            New RotarySwcHeader(_repository, WellDefn, rotarySidewallParameters),
        '            New RotarySwcData(_repository, WellDefn, rotarySidewallParameters),
        '            New RotarySwcDescription(_repository, WellDefn, rotarySidewallParameters)
        '}
        '            },
        '            New ReportCategory("Coring") With {
        '                .DatasetParameterList = coringParameters,
        '        .DatasetList = New List(Of BaseClass) From {
        '            New CoringHeader(_repository, WellDefn, coringParameters),
        '            New CoringDescription(_repository, WellDefn, coringParameters)
        '}
        '            },
        '        Me.DGRCategory,
        '        New ReportCategory("Formation Tops") With {
        '            .DatasetList = New List(Of BaseClass) From {
        '                New FormationHeader(_repository, WellDefn),
        '                New FormationTops(_repository, WellDefn),
        '                New FormationTopsFiltered(_repository, WellDefn, getUserSetParameters)
        '            }
        '        },
        '        New ReportCategory("Logging While Drilling") With {
        '            .DatasetParameterList = lwdParameters,
        '            .DatasetList = New List(Of BaseClass) From {
        '                New LwdRunData(_repository, WellDefn, lwdParameters),
        '                New LwdHoleData(_repository, WellDefn, lwdParameters),
        '                New LwdDrillingData(_repository, WellDefn, lwdParameters),
        '                New LwdBitData(_repository, WellDefn, lwdParameters),
        '                New LwdMudDataWaterBased(_repository, WellDefn, lwdParameters),
        '                New LwdMudDataOilBased(_repository, WellDefn, lwdParameters),
        '                New LwdTelemetry(_repository, WellDefn, lwdParameters),
        '                New LwdTelemetryBattery(_repository, WellDefn, lwdParameters),
        '                New LwdTool(_repository, WellDefn, lwdParameters),
        '                New LwdDataAcquisition(_repository, WellDefn, lwdParameters),
        '                New LwdOperations(_repository, WellDefn, lwdParameters),
        '                New LwdTimeAnalysis(_repository, WellDefn, lwdParameters),
        '                New LWDCrosstab(_repository, WellDefn, lwdParameters)
        '            }
        '        },
        '         New ReportCategory("Lessons") With {
        '            .DatasetList = New List(Of BaseClass) From {
        '                New LessonByFormation(_repository, WellDefn),
        '                New LessonByCategory(_repository, WellDefn)
        '            }
        '        },
        '        New ReportCategory("Discussions") With {
        '            .DatasetList = Me.CreateDiscussionDatasets().ToList()
        '        },
        '        New ReportCategory("Parameters") With {
        '            .DatasetList = New List(Of BaseClass) From {
        '                New PrintDate(_repository, WellDefn)
        '            }
        '        },
        '        New ReportCategory("Last5Survey") With {
        '            .DatasetParameterList = last5SurveyDate,
        '            .DatasetList = New List(Of BaseClass) From {
        '                objDgrSurvey
        '            }
        '        },
        '        New ReportCategory("PlatformSlot") With {
        '                .DatasetParameterList = platformSlot,
        '                .DatasetList = New List(Of BaseClass) From {
        '                    New PlatformSlotLocationDetail(_repository, platformSlot)
        '                }
        '            },
        '        New ReportCategory("Document") With {
        '                .DatasetList = New List(Of BaseClass) From {
        '                    New LinkedDocument(_repository, WellDefn)
        '                }
        '            }
        '        }
        '        'New ReportCategory("DgrTest") With {
        '        '    .DatasetList = New List(Of BaseClass) From {
        '        '        New DgrSurvey(_repository, WellDefn)
        '        '    }
        '        '}
        '        '}

        Exit Sub

errorhandler:
        'OnClassError(Me, New Exception("Failed to populate dataset " & populatedtable & ". Related reports might not working. Please check your data input.", Err.GetException()))    'ARS-20121008

        Logger.Log(New Exception("Failed to populate dataset " & populatedtable & ". Related reports might not working. Please check your data input. " & Err.Description, Err.GetException()))
        Resume Next


    End Sub


    Public Sub refreshDGRTest(ByVal rep As DataRepository, ByVal wellDefn As WellDefinition, ByVal plist As List(Of DatasetParameter))
        Dim report As ReportCategory
        report = New ReportCategory("DgrTest") With {
        .DatasetParameterList = plist,
        .DatasetList = New List(Of BaseClass) From {
                New DgrSurvey(rep, wellDefn, plist)
            }
    }

    End Sub

    Private Function CreateDiscussionDatasets() As IEnumerable(Of BaseClass)
        Using conn = New SqlClient.SqlConnection(_repository.dbConnectionString)
            conn.Open()

            Dim sql = <temp>
                        SELECT 
                            LU_Discuss.DisName,
                            Discuss.DiscussTxt
                        FROM LU_Discuss 
                        INNER JOIN Discuss ON LU_Discuss.DisTypeID = Discuss.DisTypeID
                        WHERE Discuss.HoleID = '<%= Me.WellDefn.HoleId %>'
                        ORDER BY DisName
</temp>.Value

            Using cmd = New SqlClient.SqlCommand(sql, conn)
                Using reader = cmd.ExecuteReader()
                    Dim dt As New DataTable
                    dt.Load(reader)

                    Dim discussions = Aggregate row In dt.Rows.Cast(Of DataRow)()
                                      Select New Discussion(_repository, row.Field(Of String)("DisName"), row.Field(Of String)("DiscussTxt"))
                                      Into ToList()

                    Return discussions.Cast(Of BaseClass)()
                End Using
            End Using
        End Using
    End Function

    Public Function GetBaseList(ByVal tblName As String) As BaseClass
        'Add YFC 
        'Merubah internalname dari kalimat 'Crosstab' menjadi 'CrossTab'
        '-----------------------------------------------------------------------------------------------------------------------
        If Right(tblName, 8) = "Crosstab" Then
            tblName = Mid(tblName, 1, Len(tblName) - 8) & "CrossTab"
        End If
        '-----------------------------------------------------------------------------------------------------------------------

        '//ARS-20120210
        If Me.CategoryList Is Nothing Then
            Me.BuildCategoryList(_repository)
        End If

        Return Aggregate cat In Me.CategoryList
               From bc In cat.DatasetList
               Where bc.InternalName.ToUpper.Trim() = tblName.ToUpper.Trim()
               Select bc
               Into FirstOrDefault()
    End Function

    Public Function GetCategory(ByVal tblName As String) As ReportCategory
        '//ARS-20120210
        If Me.CategoryList Is Nothing Then
            Me.BuildCategoryList(_repository)
        End If

        Dim obj = Aggregate cat In Me.CategoryList
               Where Aggregate bc In cat.DatasetList
                     Into Any(bc.InternalName = tblName)
               Into FirstOrDefault()
        Return obj
    End Function


    Public Function GetPropertyData(ByVal baseClassName As String, ByVal fieldName As String, ByVal plist As List(Of DatasetParameter)) As List(Of Object)
        Try
            Dim bc As BaseClass = GetBaseList(baseClassName)
            Dim vals As New List(Of Object)

            'Dim realFieldName As String = fieldName.Replace("_UOM", "")
            If fieldName.EndsWith("_UOM") Then
                vals.Add("")
                Return vals
            End If


            If bc IsNot Nothing Then
                Dim recordCount = bc.PropertyList(0).BaseValues.Count

                For i As Integer = 0 To recordCount - 1
                    'get the matching property
                    For Each bp In From p In bc.PropertyList
                        If bp.PropertyName = fieldName AndAlso bp.BaseValues.Count > 0 AndAlso ApplyFilter(plist, bp.BaseValues(i).BaseKey) AndAlso Not bp.BaseValues(i).ValueIsNull Then
                            'YFC 20120528 ditambah untuk field print date
                            If bp.PropertyName = "PrintDate" Then
                                Dim objDate As Object
                                objDate = Date.Now
                                vals.Add(objDate)
                            Else
                                vals.Add(bp.BaseValues(i).BaseValue)
                            End If

                        End If
                    Next
                Next
            End If
            Return vals
        Catch ex As Exception

            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try
    End Function

    'YFC 20130228
    Public Function GetBaseClass(ByVal baseClassName As String) As BaseClass
        Dim bc As BaseClass = GetBaseList(baseClassName)

        Return bc
    End Function

    Public Function GetTableData(ByVal baseClassName As String, ByVal plist As List(Of DatasetParameter)) As DataTable
        Dim dt As New DataTable(baseClassName)
        Dim bc As BaseClass = GetBaseList(baseClassName)
        Dim propertyName As String = String.Empty



        Try

            If bc IsNot Nothing Then 'YFC 20130214
                If ((bc.Category = "DGRLast5Survey" And bc.DatasetParameterList.Count = 0) Or (bc.Category = "DGRLesson" And bc.DatasetParameterList.Count = 0)) Then
                Else
                    If bc.PropertyList.Count > 0 Then
                        For Each bp As BaseProperty In bc.PropertyList
                            dt.Columns.Add(bp.PropertyName, bp.BaseType)
                        Next

                        Dim recordCount = bc.PropertyList(0).BaseValues.Count


                        For i As Integer = 0 To recordCount - 1
                            Dim addrow As Boolean = False
                            Dim r As DataRow = dt.NewRow
                            'get the matching property
                            For Each col As DataColumn In dt.Columns
                                For Each bp As BaseProperty In bc.PropertyList
                                    Try
                                        If bp.PropertyName = col.ColumnName Then
                                            propertyName = bp.PropertyName
                                            If ApplyFilter(plist, bp.BaseValues(i).BaseKey) Then
                                                addrow = True

                                                If bp.BaseValues(i).BaseValue Is Nothing Then
                                                    r(col) = DBNull.Value
                                                Else

                                                    r(col) = bp.BaseValues(i).BaseValue
                                                End If
                                            End If
                                        End If
                                    Catch ex As Exception
                                        If r(col).GetType() <> bp.PropertyName.GetType() Then
                                            Throw New Exception("There was problem when creating report, field " & bp.PropertyName & " in table " & baseClassName & " has wrong type.", ex)
                                        Else
                                            Throw New Exception("There was problem when creating report, field " & bp.PropertyName & " in table " & baseClassName & " couldn't be found.", ex)
                                        End If
                                    End Try

                                Next
                            Next
                            If addrow Then
                                dt.Rows.Add(r)
                            End If

                        Next
                    End If
                End If
            End If

            Return dt
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)

        End Try


    End Function

    Private Function ApplyFilter(ByVal plist As List(Of DatasetParameter), ByVal inKey As String) As Boolean
        If plist Is Nothing OrElse plist.Count = 0 Then
            Return True
        End If

        For Each dp As DatasetParameter In plist
            If dp.Include AndAlso dp.ParameterKey = inKey Then
                Return True
            End If
        Next
        Return False
    End Function

    Private Function getWirelineParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT WHAuto as 'ParameterKey',  'Suite '  + Suite as 'ParameterDescription' " &
            " FROM Wireline_Header_Table " &
            " WHERE HoleId = " & BaseClass.SqlGUID(WellDefn.HoleId) &
            " ORDER BY Suite"



            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    Public Function GetWirelineParametersForRWEB5() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT WHAuto as 'ParameterKey',  'Suite '  + Suite as 'ParameterDescription' " &
            " FROM Wireline_Header_Table " &
            " WHERE HoleId = " & BaseClass.SqlGUID(WellDefn.HoleId) &
            " ORDER BY Suite"



            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription"))), True))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function


    Private Function getSWCParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty
            SQL = "SELECT Wireline_Run_Table.WRAuto as 'ParameterKey' " &
                  " ,'Suite '  + Suite + ' / Run ' + Run_Number as 'ParameterDescription' " &
            " , (SELECT COUNT(Shot_Number) FROM SWC_Shot_Table WHERE SWC_Shot_Table.WRAuto = Wireline_Run_Table.WRAuto ) as 'NumShots'" &
            " FROM Wireline_Header_Table, Wireline_Run_Table " &
            " WHERE HoleId = " & BaseClass.SqlGUID(WellDefn.HoleId) &
            " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto " &
            " ORDER BY Dates, Suite, Wireline_Run_Table.Seq"




            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    If CInt(row.Item("NumShots")) > 0 Then
                        pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                    End If
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    Private Function getLWDParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT LWDHeader_ID as 'ParameterKey', RunNo,ServiceDate, ToolString_Desc " &
                  " FROM LWD_Header" &
                  " WHERE Hole_ID = " & BaseClass.SqlGUID(WellDefn.HoleId) &
                  " ORDER BY RunNo"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    Dim desc As String = String.Empty

                    If Not IsDBNull(row.Item("RunNo")) Then
                        desc = "Run #" & CInt(row.Item("RunNo"))
                    End If
                    If Not IsDBNull(row.Item("ServiceDate")) Then
                        desc += " " & DirectCast(row.Item("ServiceDate"), Date).ToString("dd-MMM-yyyy")
                    End If
                    If Not IsDBNull(row.Item("ToolString_Desc")) Then
                        desc += " " & CStr(row.Item("ToolString_Desc"))
                    End If


                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, desc))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    Private Function getWirelinePressureParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty


            SQL = "SELECT Wireline_Run_Table.WRAuto as 'ParameterKey'"
            SQL += " ,'Suite '  + Suite + ' / Run ' + Run_Number as 'ParameterDescription' "
            SQL += " FROM Wireline_Header_Table, Wireline_Run_Table  "
            SQL += " WHERE HoleId = " & BaseClass.SqlGUID(WellDefn.HoleId)
            SQL += " and (SELECT COUNT(*) FROM Wireline_Pressure_Data_Table "
            SQL += " WHERE Wireline_Pressure_Data_Table.WRAuto = Wireline_Run_Table.WRAuto ) > 0 "
            SQL += " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto "
            SQL += " ORDER BY Suite, Wireline_Run_Table.Seq"


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function


    Private Function getLWDPressureParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty


            SQL = "SELECT LWDHeader_ID as 'ParameterKey'"
            SQL += " ,'Suite None / Run ' + Convert(nvarchar(10),RunNo) as 'ParameterDescription' "
            SQL += " FROM LWD_HEADER "
            SQL += " WHERE Hole_Id = " & BaseClass.SqlGUID(WellDefn.HoleId)
            SQL += " ORDER BY RunNo"


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function



    Private Function getDailyGeologicalReportParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT MRAuto as 'ParameterKey', Report_Date, Report_Number, Midnight_Depth, Six_am_Depth, MRAuto"
            SQL = SQL & " FROM Morning_Report_Table"
            SQL = SQL & " WHERE HoleId = " & BaseClass.SqlGUID(WellDefn.HoleId)
            SQL = SQL & " ORDER BY Report_Number"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)



            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    Dim desc As String = String.Empty

                    If Not IsDBNull(row.Item("Report_Date")) Then
                        desc = DirectCast(row.Item("Report_Date"), Date).ToString("dd-MMM-yyyy")
                    End If
                    If Not IsDBNull(row.Item("Report_Number")) Then
                        desc += " #" & CDbl(BaseClass.CToDouble(row.Item("Report_Number")))
                    End If

                    Dim umType As UnitConvertor.UnitMeasurmentType


                    Select Case WellDefn.WellUom
                        Case "CustomUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Custom
                        Case "ImperialUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Imperial
                        Case "MetricUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Metric
                        Case "API_Units_Id"
                            umType = UnitConvertor.UnitMeasurmentType.API
                    End Select

                    If Not IsDBNull(row.Item("Midnight_Depth")) Then
                        Dim newVal As Double
                        Dim lbl As String
                        _repository.Convertor.GetValue("Morning_Report_TableMidnight_Depth", CDbl(BaseClass.CToDouble(row.Item("Midnight_Depth"))), umType, newVal)
                        lbl = _repository.Convertor.GetLabel("Morning_Report_TableMidnight_Depth", umType)

                        desc += " @ " + newVal.ToString("0.0") + lbl
                    End If
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, desc))
                Next

            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    'YFC 20140622
    Private Function getDailyGeologicalReportForLWDParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT " &
                    " CASE WHEN (SELECT TOP 1 LWDHeader_ID FROM LWD_Header C WHERE C.ServiceDate <= Report_Date And C.Hole_Id = " & BaseClass.SqlGUID(WellDefn.HoleId) & ") IS NULL THEN '00000000-0000-0000-0000-000000000000' ELSE (SELECT TOP 1 LWDHeader_ID FROM LWD_Header C WHERE C.ServiceDate <= Report_Date And C.Hole_Id = " & BaseClass.SqlGUID(WellDefn.HoleId) & ") END  as 'ParameterKey' " &
                    " , Report_Date, Report_Number, Midnight_Depth, Six_am_Depth, MRAuto " &
                    " FROM Morning_Report_Table " &
                    " WHERE HoleId = " & BaseClass.SqlGUID(WellDefn.HoleId) &
                    " ORDER BY Report_Number"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)

            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    Dim desc As String = String.Empty

                    If Not IsDBNull(row.Item("Report_Date")) Then
                        desc = DirectCast(row.Item("Report_Date"), Date).ToString("dd-MMM-yyyy")
                    End If
                    If Not IsDBNull(row.Item("Report_Number")) Then
                        desc += " #" & CDbl(BaseClass.CToDouble(row.Item("Report_Number")))
                    End If

                    Dim umType As UnitConvertor.UnitMeasurmentType


                    Select Case WellDefn.WellUom
                        Case "CustomUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Custom
                        Case "ImperialUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Imperial
                        Case "MetricUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Metric
                        Case "API_Units_Id"
                            umType = UnitConvertor.UnitMeasurmentType.API
                    End Select

                    If Not IsDBNull(row.Item("Midnight_Depth")) Then
                        Dim newVal As Double
                        Dim lbl As String
                        _repository.Convertor.GetValue("Morning_Report_TableMidnight_Depth", CDbl(BaseClass.CToDouble(row.Item("Midnight_Depth"))), umType, newVal)
                        lbl = _repository.Convertor.GetLabel("Morning_Report_TableMidnight_Depth", umType)

                        desc += " @ " + newVal.ToString("0.0") + lbl
                    End If
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, desc))
                Next

            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    'YFC 20141020
    Public Function GetReportShowHide(ByVal pHoleIdKey As String) As ReportParameter
        Dim pList As ReportParameter = Nothing
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " Select MineralogyTable, MineralogyChart, MineralogyPlots, OrganicsTable, OrganicsChart, OrganicsPlots, BrittlenessTable, BrittlenessChart, BrittlenessPlots  From FTiR_Report " & _
                  " Where HoleId = " & BaseClass.SqlGUID(pHoleIdKey) & ""

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)

            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList = New ReportParameter(pHoleIdKey, CBool(row.Item("OrganicsTable")), CBool(row.Item("OrganicsChart")), CBool(row.Item("OrganicsPlots")),
                                                  CBool(row.Item("MineralogyTable")), CBool(row.Item("MineralogyChart")), CBool(row.Item("MineralogyPlots")),
                                                CBool(row.Item("BrittlenessTable")), CBool(row.Item("BrittlenessChart")), CBool(row.Item("BrittlenessPlots")))

                Next
            Else
                pList = New ReportParameter(pHoleIdKey, False, False, False,
                                                  False, False, False,
                                                  False, False, False)
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    Private Function getRotarySideWallParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Wireline_Header_Table.WHAuto , HoleID, [Dates],  Suite, " &
                 " Wireline_Run_Table.WRAuto as 'ParameterKey', Run_Number, Tool_String, " &
                 " (SELECT COUNT(*) FROM tblMcores" &
                  " WHERE tblMcores.WRAuto = Wireline_Run_Table.WRAuto" &
                  " ) NumCores" &
                " FROM Wireline_Header_Table, Wireline_Run_Table " &
                " WHERE HoleId = " & BaseClass.SqlGUID(WellDefn.HoleId) &
                " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto " &
                " ORDER BY Suite, Wireline_Run_Table.Seq"




            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)



            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    Dim desc As String = String.Empty

                    If Not IsDBNull(row.Item("NumCores")) Then
                        If CInt(row.Item("NumCores")) > 0 Then
                            desc = String.Format("Suite {0} / Run {1}", row.Item("Suite"), row.Item("Run_Number"))

                            pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, desc))
                        End If


                    End If
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    Private Function getCoringParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT CHAuto as 'ParameterKey', 'Core ' + cast(Core_Number as varchar(20)) as 'ParameterDescription'   " &
                    " FROM Core_Header_Table " &
                    " WHERE HoleID = " & BaseClass.SqlGUID(WellDefn.HoleId) &
                    " ORDER BY Core_Number"


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)

            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                Next
            End If


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    '//YFC 20120420
    Private Function getGeothermalGradientParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "Select WMAuto as 'ParameterKey', 'Suite '  + Suite + ' / Date Mud Check ' + convert(varchar(10), Date_Mud_Check, 103) as 'ParameterDescription' "
            SQL += " From Wireline_Mud_Table a  "
            SQL += " Inner Join  Wireline_Header_Table b on a.WHAuto = b.WHAuto "
            SQL += " WHERE a.WHAuto in (SELECT WHAuto  "
            SQL += " FROM ( Wireline_Header_Table "
            SQL += " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Wireline_Header_Table.WHAuto = L.LLSourceId)  "
            SQL += " Left Join (Select Distinct SourceId from Linked_Docs) D on Wireline_Header_Table.WHAuto = D.SourceId  "
            SQL += " WHERE HoleId = " & BaseClass.SqlGUID(WellDefn.HoleId) & ") order by Suite"


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList
    End Function

    Public Function GetGeothermalGradientParametersForRWEB5() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "Select WMAuto as 'ParameterKey', 'Suite '  + Suite + ' / Date Mud Check ' + convert(varchar(10), Date_Mud_Check, 103) as 'ParameterDescription' "
            SQL += " From Wireline_Mud_Table a  "
            SQL += " Inner Join  Wireline_Header_Table b on a.WHAuto = b.WHAuto "
            SQL += " WHERE a.WHAuto in (SELECT WHAuto  "
            SQL += " FROM ( Wireline_Header_Table "
            SQL += " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Wireline_Header_Table.WHAuto = L.LLSourceId)  "
            SQL += " Left Join (Select Distinct SourceId from Linked_Docs) D on Wireline_Header_Table.WHAuto = D.SourceId  "
            SQL += " WHERE HoleId = " & BaseClass.SqlGUID(WellDefn.HoleId) & ") order by Suite"


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription"))), True))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList
    End Function


    Public Function getGeothermalGradientParameters(ByVal pSuiteNo As String) As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "Select WMAuto as 'ParameterKey', 'Suite '  + Suite + ' / Date Mud Check ' + convert(varchar(10), Date_Mud_Check, 103) as 'ParameterDescription' "
            SQL += " From Wireline_Mud_Table a  "
            SQL += " Inner Join  Wireline_Header_Table b on a.WHAuto = b.WHAuto "
            SQL += " WHERE a.WHAuto in (SELECT WHAuto  "
            SQL += " FROM ( Wireline_Header_Table "
            SQL += " Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Wireline_Header_Table.WHAuto = L.LLSourceId)  "
            SQL += " Left Join (Select Distinct SourceId from Linked_Docs) D on Wireline_Header_Table.WHAuto = D.SourceId  "
            SQL += " WHERE HoleId = " & BaseClass.SqlGUID(WellDefn.HoleId) & " And WHAuto = " & BaseClass.SqlGUID(pSuiteNo) & ") order by Suite"


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription"))), True))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList
    End Function


    '//YFC 20120531
    Private Function getSurveyFilterParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " Select Dir_Survey_ID as 'ParameterKey', Survey_Name + Case Definitive_Survey WHEN 1 THEN ' * ' ELSE ' ' END + ' - ' + Convert(varchar(10),Survey_Date, 103) as 'ParameterDescription' From Dir_Survey_Hdr "
            SQL += " WHERE Hole_ID = " & BaseClass.SqlGUID(WellDefn.HoleId) & " And Well_ID = " & BaseClass.SqlGUID(WellDefn.WellId) & " order by Survey_Name "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList
    End Function

    Private Function getGasSummaryParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty


            SQL = "Select gas_type as 'ParameterKey', gas_description as 'ParameterDescription' "
            SQL += " from Gas_Types  "
            SQL += " where gas_type in (SELECT Gas_Type "
            SQL += " FROM tblSidetrack ST, Morning_Report_Table MR, Gas_Table GT "
            SQL += " WHERE ST.WellID = " & BaseClass.SqlGUID(WellDefn.WellId)
            SQL += " AND MR.HoleID = ST.HoleID "
            SQL += " AND GT.MRAuto = MR.MRAuto ) "
            SQL += " ORDER BY Gas_Type "


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    Private Function getUserSetParameters() As List(Of DatasetParameter)
        '//ARS-Task-999
        '// Just note: this function is used for FormationTopsFiltered only
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty


            SQL = "Select UserSetID as 'ParameterKey', UserSetName as 'ParameterDescription' "
            SQL += " from lu_userset  "
            SQL += " ORDER BY UserSetID "


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    'Public Function getDepthForSurvey(ByVal rep As DataRepository, ByVal holeId As String, ByVal dblDepth As Double) As List(Of DatasetParameter)
    '    Dim pList As New List(Of DatasetParameter)
    '    Dim conn As New SqlClient.SqlConnection(rep.dbConnectionString)
    '    Try
    '        conn.Open()
    '        Dim SQL As String = String.Empty

    '        SQL = "SELECT Top 5 A.Station_ID As 'ParameterKey', 'Depth: ' + Convert(VarChar(50), A.Survey_Depth) as 'ParameterDescription' "
    '        SQL += "FROM Dir_Survey_Station A Inner Join Dir_Survey_Hdr B On A.Dir_Survey_ID = B.Dir_Survey_ID "
    '        SQL += "WHERE B.Hole_ID = " & BaseClass.SqlGUID(holeId) & " And B.Definitive_Survey = 1 And A.Survey_Depth <= " & dblDepth & " "
    '        SQL += "ORDER BY A.Survey_Depth Desc"

    '        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

    '        Dim reader As SqlDataReader
    '        reader = cmd.ExecuteReader()

    '        Dim dt As New DataTable
    '        dt.Load(reader)

    '        Dim dv As New DataView
    '        dv = dt.AsDataView
    '        dv.Sort = "ParameterDescription Asc "
    '        dt = dv.ToTable


    '        If dt.Rows.Count > 0 Then
    '            For Each row As DataRow In dt.Rows
    '                pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(row.Item("ParameterDescription"))))
    '            Next
    '        End If

    '        reader.Close()
    '        cmd.Dispose()
    '        conn.Close()
    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try

    '    Return pList

    'End Function

    Public Function getPrimaryCategoriesForLessonLearn(Optional ByRef blnDGRTemplate As Boolean = False) As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)

        Try
            If Not blnDGRTemplate Then
                Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)

                conn.Open()
                Dim SQL As String = String.Empty
                SQL = "SELECT CatID As 'ParameterKey',  CatName As 'ParameterDescription' "
                SQL += "FROM LU_Cat_Primary "
                SQL += "ORDER BY CatSeqNo Asc"

                Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)
                Dim reader As SqlDataReader
                reader = cmd.ExecuteReader()

                Dim dt As New DataTable
                dt.Load(reader)


                If dt.Rows.Count > 0 Then
                    For Each row As DataRow In dt.Rows
                        pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                    Next
                End If

                reader.Close()
                cmd.Dispose()
                conn.Close()
            End If

        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList
    End Function


    Private Function createProjectParameterDT() As DataTable
        Dim dt As DataTable = New DataTable()
        Dim dc As DataColumn
        'Dim dr As DataRow

        dc = New DataColumn("Seq")

        dc.DataType = System.Type.GetType("System.Int32")
        dt.Columns.Add(dc)

        dc = New DataColumn("ParameterKey")
        dc.DataType = System.Type.GetType("System.Guid")
        dt.Columns.Add(dc)

        dc = New DataColumn("ParameterDescription")
        dc.DataType = System.Type.GetType("System.String")
        dt.Columns.Add(dc)

        Return dt
    End Function

    'Private Sub holeIdProjectAll(ByVal conn As SqlClient.SqlConnection, ByVal holeId As String)
    '    strParentHoleId = Me.getHoleIdProjectAll(conn, holeId)
    '    If strParentHoleId <> String.Empty Then
    '        strFilter = strFilter & "( ST.HoleID = '" & strParentHoleId & "') OR "

    '    End If
    'End Sub

    Private Function getHoleIdProjectAll(ByVal conn As SqlClient.SqlConnection, ByVal holeId As String) As String
        Dim dt As New DataTable
        conn.Open()
        Dim SQL As String = String.Empty
        SQL = "select ParentHoleId from tblSideTrack ST where ( ST.HoleID = '" & holeId.ToString() & "') "

        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)
        Dim reader As SqlDataReader
        reader = cmd.ExecuteReader()

        dt.Load(reader)

        reader.Close()
        cmd.Dispose()
        conn.Close()

        Dim strHoleId As String = String.Empty
        If dt.Rows(0)("ParentHoleId") IsNot Nothing Then
            strHoleId = dt.Rows(0)("ParentHoleId").ToString()
        End If

        
        Return strHoleId
    End Function

    Private Function getProjectAll(ByRef UserId As String, ByVal dbConnectionString As String, ByRef HoleIdMulti As System.Collections.ObjectModel.ObservableCollection(Of String)) As DataTable
        Dim strKoneksi As String = String.Empty
        If dbConnectionString <> String.Empty Then
            strKoneksi = dbConnectionString
        Else
            strKoneksi = _repository.dbConnectionString
        End If

        Dim conn As New SqlClient.SqlConnection(strKoneksi)
        Dim dt As New DataTable
        Dim strFilter As String = String.Empty
        Dim strParentHoleId As String = String.Empty
        
        Try
            If HoleIdMulti IsNot Nothing Then
                If HoleIdMulti IsNot Nothing And HoleIdMulti.Count > 0 Then
                    For intI As Integer = 0 To HoleIdMulti.Count - 1
                        'If intI = 0 Then
                        '    strFilter = " AND "
                        'End If
                        strFilter = strFilter & "( ST.HoleID = '" & HoleIdMulti(intI) & "') OR "

                        'strParentHoleId = Me.getHoleIdProjectAll(conn, HoleIdMulti(intI))
                        'If strParentHoleId <> String.Empty Then
                        '    strFilter = strFilter & "( ST.HoleID = '" & strParentHoleId & "') OR "

                        '    'strNewParentHoleId = Me.getHoleIdProjectAll(conn, strParentHoleId)
                        '    'If strNewParentHoleId <> String.Empty Then
                        '    '    strFilter = strFilter & "( ST.HoleID = '" & strNewParentHoleId & "') OR "
                        '    'End If
                        'End If
                    Next

                    strFilter = Mid(strFilter, 1, Len(strFilter) - 3)
                Else
                    strFilter = " ( ST.HoleID = '" & _repository.CurrentHoleId & "')"
                End If
            End If
            

            conn.Open()
            Dim SQL As String = String.Empty
            SQL = "SELECT ST.HoleID, W.Seq As WellID, Case Sidetrack When 0 Then W.Well Else ST.WellType END As ParameterDescription "
            SQL += "FROM tblSideTrack AS ST "
            SQL += "INNER JOIN Well_Table AS W ON ST.WellID = W.Seq "
            SQL += "INNER JOIN Well_Projects AS WP ON W.Project_ID = WP.Project_ID "
            SQL += "INNER JOIN Well_User_Sec ON W.Seq = Well_User_Sec.Well_ID AND Well_User_Sec.Sec_User = " & BaseClass.SqlGUID(UserId) & "  "
            SQL += "WHERE " & strFilter
            SQL += "ORDER BY WP.Project_Name ASC" ', W.Well, ST.HoleID "

            'Dim SQL As String = String.Empty
            'SQL = "SELECT ST.HoleID, W.Seq As WellID, Case Sidetrack When 0 Then W.Well Else ST.WellType END As ParameterDescription "
            'SQL += "FROM tblSideTrack AS ST "
            'SQL += "INNER JOIN Well_Table AS W ON ST.WellID = W.Seq "
            'SQL += "INNER JOIN Well_Projects AS WP ON W.Project_ID = WP.Project_ID "
            'SQL += "WHERE ParentHoleId IS NULL " & strFilter
            'SQL += "ORDER BY WP.Project_Name ASC"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)
            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    'Private Function getProjectAll(ByRef UserId As String, ByRef HoleIdMulti As System.Collections.ObjectModel.ObservableCollection(Of String)) As DataTable
    '    Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
    '    Dim dt As New DataTable
    '    Dim strFilter As String = String.Empty
    '    Dim strParentHoleId As String = String.Empty
    '    Dim strNewParentHoleId As String = String.Empty

    '    Try
    '        If HoleIdMulti IsNot Nothing And HoleIdMulti.Count > 0 Then
    '            For intI As Integer = 0 To HoleIdMulti.Count - 1
    '                If intI = 0 Then
    '                    strFilter = " AND "
    '                End If
    '                strFilter = strFilter & "( ST.HoleID = '" & HoleIdMulti(intI) & "') OR "

    '                strParentHoleId = Me.getHoleIdProjectAll(conn, HoleIdMulti(intI))
    '                If strParentHoleId <> String.Empty Then
    '                    strFilter = strFilter & "( ST.HoleID = '" & strParentHoleId & "') OR "

    '                    'strNewParentHoleId = Me.getHoleIdProjectAll(conn, strParentHoleId)
    '                    'If strNewParentHoleId <> String.Empty Then
    '                    '    strFilter = strFilter & "( ST.HoleID = '" & strNewParentHoleId & "') OR "
    '                    'End If
    '                End If
    '            Next

    '            'If strFilter 
    '            strFilter = Mid(strFilter, 1, Len(strFilter) - 3)
    '        Else
    '            strFilter = " AND ( ST.HoleID = '" & _repository.CurrentHoleId & "')"
    '        End If

    '        conn.Open()
    '        Dim SQL As String = String.Empty
    '        SQL = "SELECT DISTINCT ST.HoleID, W.Seq As WellID, Case Sidetrack When 0 Then W.Well Else ST.WellType END As ParameterDescription "
    '        SQL += "FROM tblSideTrack AS ST "
    '        SQL += "INNER JOIN Well_Table AS W ON ST.WellID = W.Seq "
    '        SQL += "INNER JOIN Well_Projects AS WP ON W.Project_ID = WP.Project_ID "
    '        SQL += "INNER JOIN Well_User_Sec ON W.Seq = Well_User_Sec.Well_ID "
    '        SQL += "WHERE Well_User_Sec.Sec_User = " & BaseClass.SqlGUID(UserId) & " AND ParentHoleId IS NULL " & strFilter
    '        'SQL += "ORDER BY WP.Project_Name ASC" ', W.Well, ST.HoleID "

    '        'Dim SQL As String = String.Empty
    '        'SQL = "SELECT ST.HoleID, W.Seq As WellID, Case Sidetrack When 0 Then W.Well Else ST.WellType END As ParameterDescription "
    '        'SQL += "FROM tblSideTrack AS ST "
    '        'SQL += "INNER JOIN Well_Table AS W ON ST.WellID = W.Seq "
    '        'SQL += "INNER JOIN Well_Projects AS WP ON W.Project_ID = WP.Project_ID "
    '        'SQL += "WHERE ParentHoleId IS NULL " & strFilter
    '        'SQL += "ORDER BY WP.Project_Name ASC"

    '        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)
    '        Dim reader As SqlDataReader
    '        reader = cmd.ExecuteReader()

    '        dt.Load(reader)

    '        reader.Close()
    '        cmd.Dispose()
    '        conn.Close()
    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try

    '    Return dt
    'End Function

    'Private Function getProjectAll(ByRef UserId As String, ByVal dbConnectionString As String) As DataTable
    '    Dim conn As New SqlClient.SqlConnection(dbConnectionString)
    '    Dim dt As New DataTable


    '    Try
    '        conn.Open()
    '        Dim SQL As String = String.Empty
    '        SQL = "SELECT DISTINCT ST.HoleID, W.Seq As WellID, Case Sidetrack When 0 Then W.Well Else ST.WellType END As ParameterDescription "
    '        SQL += "FROM tblSideTrack AS ST "
    '        SQL += "INNER JOIN Well_Table AS W ON ST.WellID = W.Seq "
    '        SQL += "INNER JOIN Well_Projects AS WP ON W.Project_ID = WP.Project_ID "
    '        SQL += "INNER JOIN Well_User_Sec ON W.Seq = Well_User_Sec.Well_ID "
    '        SQL += "WHERE Well_User_Sec.Sec_User = " & BaseClass.SqlGUID(UserId) & " AND ParentHoleId IS NULL "
    '        'SQL += "ORDER BY WP.Project_Name ASC" ', W.Well, ST.HoleID "

    '        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)
    '        Dim reader As SqlDataReader
    '        reader = cmd.ExecuteReader()

    '        dt.Load(reader)

    '        reader.Close()
    '        cmd.Dispose()
    '        conn.Close()
    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try

    '    Return dt
    'End Function

    Private Function getCountSideTrack(ByVal WellID As String) As Integer
        Return getCountSideTrack(WellID, _repository.dbConnectionString)
    End Function

    Private Function getCountSideTrack(ByVal WellID As String, ByVal dbConnection As String) As Integer
        Dim conn As New SqlClient.SqlConnection(dbConnection)
        Dim dt As New DataTable
        Dim countRow As Integer = 0

        Try
            conn.Open()
            Dim SQL As String = String.Empty
            SQL = "SELECT DISTINCT ST.HoleID "
            SQL += "FROM tblSideTrack AS ST "
            SQL += "INNER JOIN Well_Table AS W ON ST.WellID = W.Seq "
            SQL += "INNER JOIN Well_Projects AS WP ON W.Project_ID = WP.Project_ID "
            SQL += "INNER JOIN Well_User_Sec ON W.Seq = Well_User_Sec.Well_ID "
            SQL += "WHERE W.Seq = " & BaseClass.SqlGUID(WellID) & " AND NOT ParentHoleId IS NULL "
            'SQL += "ORDER BY WP.Project_Name, W.Well, ST.HoleID "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)
            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)
            If dt.Rows.Count > 0 Then
                countRow = dt.Rows.Count
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return countRow
    End Function

    Private Function getWellsite() As DataTable
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty
            SQL = "SELECT UserSetID, UserSetName FROM LU_UserSet "
            
            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)
            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Private Function getSideTrack(ByVal HoleID As String) As DataTable
        Return getSideTrack(HoleID, _repository.dbConnectionString)
    End Function


    Private Function getSideTrack(ByVal HoleID As String, ByVal dbConnectionString As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty
            SQL = "SELECT DISTINCT ST.HoleID, Case Sidetrack When 0 Then W.Well Else ST.WellType END As ParameterDescription "
            SQL += "FROM tblSideTrack AS ST "
            SQL += "INNER JOIN Well_Table AS W ON ST.WellID = W.Seq "
            SQL += "INNER JOIN Well_Projects AS WP ON W.Project_ID = WP.Project_ID "
            SQL += "INNER JOIN Well_User_Sec ON W.Seq = Well_User_Sec.Well_ID "
            SQL += "WHERE ST.ParentHoleId = " & BaseClass.SqlGUID(HoleID) & " AND NOT ParentHoleId IS NULL "
            'SQL += "ORDER BY WP.Project_Name, W.Well, ST.HoleID "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)
            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Private Function addRow(ByVal seq As Integer, ByVal rows As Integer, ByVal dtSource As DataTable, ByVal dt As DataTable, Optional ByVal spaceSideTrack As String = "") As DataTable
        Dim dr As DataRow
        dr = dt.NewRow()
        dr("Seq") = seq
        dr("ParameterKey") = dtSource.Rows(rows)("HoleID").ToString()
        dr("ParameterDescription") = spaceSideTrack + dtSource.Rows(rows)("ParameterDescription").ToString()
        dt.Rows.Add(dr)

        Return dt
    End Function

    Public Function getProjectForLessonLearn(ByRef UserId As String, ByRef HoleIdMulti As System.Collections.ObjectModel.ObservableCollection(Of String), ByVal dbConnectionString As String) As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim dtProject As DataTable = getProjectAll(UserId, dbConnectionString, HoleIdMulti)
        Try
            Dim dv As DataView = dtProject.DefaultView
            dv.Sort = "WellID ASC"
            dtProject = dv.ToTable()

            If dtProject.Rows.Count > 0 Then
                For Each row As DataRow In dtProject.Rows
                    pList.Add(New DatasetParameter(row.Item("HoleID").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                Next
            End If
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try



        Return pList
    End Function

    'Ini Parameter Hole Id yang dipanggil dari RWEB5 (Reporting) YFC 02102022
    Public Function getProjectForLessonLearnList(ByRef UserId As String, ByRef HoleIdMulti As System.Collections.ObjectModel.ObservableCollection(Of String), ByVal dbConnectionString As String) As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim dtProject As DataTable = getProjectAll(UserId, dbConnectionString, HoleIdMulti)
        Try
            Dim dv As DataView = dtProject.DefaultView
            dv.Sort = "WellID ASC"
            dtProject = dv.ToTable()

            If dtProject.Rows.Count > 0 Then
                For Each row As DataRow In dtProject.Rows
                    pList.Add(New DatasetParameter(row.Item("HoleID").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription"))), True))
                Next
            End If
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try



        Return pList
    End Function

    ''YFC 20130218
    'Public Function getProjectForLessonLearn(ByRef UserId As String, ByRef HoleIdMulti As System.Collections.ObjectModel.ObservableCollection(Of String), ByVal dbConnectionString As String) As List(Of DatasetParameter)
    '    Dim pList As New List(Of DatasetParameter)
    '    Dim dt As DataTable = createProjectParameterDT()
    '    Dim dtProject As DataTable = getProjectAll(UserId, dbConnectionString, HoleIdMulti)
    '    Dim countRowsSideTrack As Integer = 0
    '    Dim dtSideTrack As DataTable
    '    Dim seq As Integer = 0
    '    Dim holeID As String = String.Empty
    '    Dim space As String

    '    Try
    '        Dim guidHoleID As Guid = Guid.Empty
    '        For intI As Integer = 0 To dtProject.Rows.Count - 1
    '            If guidHoleID <> Guid.Parse(dtProject(intI)("HoleID").ToString()) Then
    '                guidHoleID = Guid.Parse(dtProject(intI)("HoleID").ToString())

    '                dt = addRow(seq, intI, dtProject, dt)
    '                seq = seq + 1

    '                holeID = dtProject.Rows(intI)("HoleID").ToString()
    '                countRowsSideTrack = getCountSideTrack(dtProject.Rows(intI)("WellID").ToString())
    '                If countRowsSideTrack > 0 Then
    '                    space = "     "
    '                    For intJ As Integer = 0 To countRowsSideTrack - 1
    '                        dtSideTrack = New DataTable()
    '                        dtSideTrack = getSideTrack(holeID)

    '                        If dtSideTrack.Rows.Count > 0 Then
    '                            dt = addRow(seq, 0, dtSideTrack, dt, space)
    '                            seq = seq + 1

    '                            holeID = dtSideTrack.Rows(0)("HoleID").ToString()
    '                            space = space + "     "
    '                        End If
    '                    Next
    '                End If
    '            End If
    '        Next

    '        Dim dv As DataView = dt.DefaultView
    '        dv.Sort = "Seq ASC"
    '        dt = dv.ToTable()

    '        If dt.Rows.Count > 0 Then
    '            For Each row As DataRow In dt.Rows
    '                pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
    '            Next
    '        End If
    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try



    '    Return pList
    'End Function

    'Public Function getProjectForLessonLearnDT(ByRef UserId As String, ByRef HoleIdMulti As System.Collections.ObjectModel.ObservableCollection(Of String), ByVal dbConnectionString As String) As DataTable
    '    Dim pList As New List(Of DatasetParameter)
    '    Dim dt As DataTable = createProjectParameterDT()
    '    Dim dtProject As DataTable = getProjectAll(UserId, dbConnectionString, HoleIdMulti)
    '    Dim countRowsSideTrack As Integer = 0
    '    Dim dtSideTrack As DataTable
    '    Dim seq As Integer = 0
    '    Dim holeID As String = String.Empty
    '    Dim space As String

    '    Try
    '        Dim guidHoleID As Guid = Guid.Empty
    '        For intI As Integer = 0 To dtProject.Rows.Count - 1
    '            If guidHoleID <> Guid.Parse(dtProject(intI)("HoleID").ToString()) Then
    '                guidHoleID = Guid.Parse(dtProject(intI)("HoleID").ToString())

    '                dt = addRow(seq, intI, dtProject, dt)
    '                seq = seq + 1

    '                holeID = dtProject.Rows(intI)("HoleID").ToString()
    '                countRowsSideTrack = getCountSideTrack(dtProject.Rows(intI)("WellID").ToString(), dbConnectionString)
    '                If countRowsSideTrack > 0 Then
    '                    space = "     "
    '                    For intJ As Integer = 0 To countRowsSideTrack - 1
    '                        dtSideTrack = New DataTable()
    '                        dtSideTrack = getSideTrack(holeID, dbConnectionString)

    '                        If dtSideTrack.Rows.Count > 0 Then
    '                            dt = addRow(seq, 0, dtSideTrack, dt, space)
    '                            seq = seq + 1

    '                            holeID = dtSideTrack.Rows(0)("HoleID").ToString()
    '                            space = space + "     "
    '                        End If
    '                    Next
    '                End If
    '            End If
    '        Next

    '        Dim dv As DataView = dt.DefaultView
    '        dv.Sort = "Seq ASC"
    '        dt = dv.ToTable()

    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try



    '    Return dt
    'End Function


    ' ''YFC 20130218
    ''Public Function getProjectForLessonLearn(ByRef UserId As String) As List(Of DatasetParameter)
    ''    Dim pList As New List(Of DatasetParameter)
    ''    Dim dt As DataTable = createProjectParameterDT()
    ''    Dim dtProject As DataTable = getProjectAll(UserId, Nothing)
    ''    Dim countRowsSideTrack As Integer = 0
    ''    Dim dtSideTrack As DataTable
    ''    Dim seq As Integer = 0
    ''    Dim holeID As String = String.Empty
    ''    Dim space As String

    ''    Try
    ''        Dim guidHoleID As Guid = Guid.Empty
    ''        For intI As Integer = 0 To dtProject.Rows.Count - 1
    ''            If guidHoleID <> Guid.Parse(dtProject(intI)("HoleID").ToString()) Then
    ''                guidHoleID = Guid.Parse(dtProject(intI)("HoleID").ToString())

    ''                dt = addRow(seq, intI, dtProject, dt)
    ''                seq = seq + 1

    ''                holeID = dtProject.Rows(intI)("HoleID").ToString()
    ''                countRowsSideTrack = getCountSideTrack(dtProject.Rows(intI)("WellID").ToString())
    ''                If countRowsSideTrack > 0 Then
    ''                    space = "     "
    ''                    For intJ As Integer = 0 To countRowsSideTrack - 1
    ''                        dtSideTrack = New DataTable()
    ''                        dtSideTrack = getSideTrack(holeID)

    ''                        If dtSideTrack.Rows.Count > 0 Then
    ''                            dt = addRow(seq, 0, dtSideTrack, dt, space)
    ''                            seq = seq + 1

    ''                            holeID = dtSideTrack.Rows(0)("HoleID").ToString()
    ''                            space = space + "     "
    ''                        End If
    ''                    Next
    ''                End If
    ''            End If
    ''        Next

    ''        Dim dv As DataView = dt.DefaultView
    ''        dv.Sort = "Seq ASC"
    ''        dt = dv.ToTable()

    ''        If dt.Rows.Count > 0 Then
    ''            For Each row As DataRow In dt.Rows
    ''                pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
    ''            Next
    ''        End If
    ''    Catch ex As Exception
    ''        Throw New Exception("Detail Error: " & ex.Message, ex)
    ''    End Try



    ''    Return pList
    ''End Function

    ''YFC 20130218
    'Public Function getProjectForLessonLearn(ByRef UserId As String) As List(Of DatasetParameter)
    '    Dim pList As New List(Of DatasetParameter)

    '    Try
    '        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)

    '        conn.Open()
    '        Dim SQL As String = String.Empty
    '        SQL = "SELECT ST.HoleID AS ParameterKey, Case Sidetrack When 0 Then W.Well Else ST.WellType END As ParameterDescription "
    '        SQL += "FROM tblSideTrack AS ST "
    '        SQL += "INNER JOIN Well_Table AS W ON ST.WellID = W.Seq "
    '        SQL += "INNER JOIN Well_Projects AS WP ON W.Project_ID = WP.Project_ID "
    '        SQL += "INNER JOIN Well_User_Sec ON W.Seq = Well_User_Sec.Well_ID "
    '        SQL += "WHERE Well_User_Sec.Sec_User = " & BaseClass.SqlGUID(UserId) & " "
    '        SQL += "ORDER BY WP.Project_Name, W.Well, ST.HoleID "

    '        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)
    '        Dim reader As SqlDataReader
    '        reader = cmd.ExecuteReader()

    '        Dim dt As New DataTable
    '        dt.Load(reader)


    '        If dt.Rows.Count > 0 Then
    '            For Each row As DataRow In dt.Rows
    '                pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
    '            Next
    '        End If

    '        reader.Close()
    '        cmd.Dispose()
    '        conn.Close()


    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try

    '    Return pList
    'End Function

    Private Function getPeriod6AM() As Boolean
        Dim blnPeriod As Boolean = False

        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT ReportPeriod FROM tblAdmin "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)

            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    If row.Item("ReportPeriod").ToString.Trim = "0" Then
                        blnPeriod = False
                    Else
                        blnPeriod = True
                    End If
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try


        Return blnPeriod
    End Function

    Public Function getDateDGRLessonLearn(ByVal MRAuto As String, Optional ByVal blnSecondIntervalDate As Boolean = False) As String
        Dim pDateDGRLessonLearn As String = String.Empty
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            If getPeriod6AM() Then
                If blnSecondIntervalDate Then
                    SQL = "SELECT Convert(varchar(19), DateAdd(hh, 24, Convert(Datetime, Convert(varchar(10), DATEADD(D, -1, Report_Date), 111) + ' 06:00:00')), 120) As Report_Date"
                    SQL = SQL & " FROM Morning_Report_Table"
                    SQL = SQL & " WHERE MRAuto = " & BaseClass.SqlGUID(MRAuto)
                Else
                    SQL = "SELECT Replace(Convert(VarChar(10), DATEADD(D, -1, Report_Date), 111) + ' 06:00:00', '/', '-') As Report_Date"
                    SQL = SQL & " FROM Morning_Report_Table"
                    SQL = SQL & " WHERE MRAuto = " & BaseClass.SqlGUID(MRAuto)
                End If
            Else
                If blnSecondIntervalDate Then
                    SQL = "SELECT Convert(varchar(19), DateAdd(hh, 30, Convert(Datetime, Convert(varchar(10), Report_Date, 111) + ' 00:00:00')), 120) As Report_Date"
                    SQL = SQL & " FROM Morning_Report_Table"
                    SQL = SQL & " WHERE MRAuto = " & BaseClass.SqlGUID(MRAuto)
                Else
                    SQL = "SELECT Replace(Convert(VarChar(10), Report_Date, 111) + ' 00:00:00', '/', '-') As Report_Date"
                    SQL = SQL & " FROM Morning_Report_Table"
                    SQL = SQL & " WHERE MRAuto = " & BaseClass.SqlGUID(MRAuto)
                End If
            End If

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)

            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pDateDGRLessonLearn = row.Item("Report_Date").ToString
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pDateDGRLessonLearn
    End Function

    'Public Function getDateDGRLessonLearn(ByVal MRAuto As String) As String
    '    Dim pDateDGRLessonLearn As String = String.Empty
    '    Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
    '    Try
    '        conn.Open()
    '        Dim SQL As String = String.Empty

    '        SQL = "SELECT Convert(VarChar(10), DATEADD(D, -1, Report_Date), 111) As Report_Date"
    '        SQL = SQL & " FROM Morning_Report_Table"
    '        SQL = SQL & " WHERE MRAuto = " & BaseClass.SqlGUID(MRAuto)

    '        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

    '        Dim reader As SqlDataReader
    '        reader = cmd.ExecuteReader()

    '        Dim dt As New DataTable
    '        dt.Load(reader)

    '        If dt.Rows.Count > 0 Then
    '            For Each row As DataRow In dt.Rows
    '                pDateDGRLessonLearn = row.Item("Report_Date").ToString
    '            Next
    '        End If

    '        reader.Close()
    '        cmd.Dispose()
    '        conn.Close()
    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try

    '    Return pDateDGRLessonLearn

    'End Function

    Public Function getDepthForSurvey(ByVal dblDepth As Double) As List(Of DatasetParameter)    'ARS-20120803

        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Top 5 A.Station_ID As 'ParameterKey',  A.Survey_Depth "
            SQL += "FROM Dir_Survey_Station A Inner Join Dir_Survey_Hdr B On A.Dir_Survey_ID = B.Dir_Survey_ID "
            SQL += "WHERE B.Hole_ID = " & BaseClass.SqlGUID(_repository.CurrentWell.WellDefn.HoleId) & " And B.Definitive_Survey = 1 And A.Survey_Depth <= " & dblDepth & " "
            SQL += "ORDER BY A.Survey_Depth Desc"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)

            Dim dv As New DataView
            dv = dt.AsDataView
            dv.Sort = "Survey_Depth Asc "
            dt = dv.ToTable

            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    Dim desc As String = String.Empty
                    Dim umType As UnitConvertor.UnitMeasurmentType

                    Select Case WellDefn.WellUom
                        Case "CustomUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Custom
                        Case "ImperialUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Imperial
                        Case "MetricUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Metric
                        Case "API_Units_Id"
                            umType = UnitConvertor.UnitMeasurmentType.API
                    End Select

                    If Not IsDBNull(row.Item("Survey_Depth")) Then
                        Dim newVal As Double
                        Dim lbl As String
                        _repository.Convertor.GetValue("Dir_Survey_StationSurvey_Depth", CDbl(row.Item("Survey_Depth")), umType, newVal)
                        lbl = _repository.Convertor.GetLabel("Dir_Survey_StationSurvey_Depth", umType)

                        desc = newVal.ToString("0.0") + " " + lbl
                    End If
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, "Depth: " + desc))


                    'pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, "Depth: " + CStr(row.Item("ParameterDescription"))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    Public Function getDepthForSurvey(ByVal dblSixAMDepth As Double, ByVal dblMidnightDepth As Double) As List(Of DatasetParameter)    'ARS-20120803

        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT A.Station_ID As 'ParameterKey',  A.Survey_Depth "
            SQL += "FROM Dir_Survey_Station A Inner Join Dir_Survey_Hdr B On A.Dir_Survey_ID = B.Dir_Survey_ID "
            SQL += "WHERE B.Hole_ID = " & BaseClass.SqlGUID(_repository.CurrentWell.WellDefn.HoleId) & " And B.Definitive_Survey = 1 And A.Survey_Depth <= " & dblSixAMDepth & " And A.Survey_Depth >= " & dblMidnightDepth & " "
            SQL += "ORDER BY A.Survey_Depth Desc"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)

            Dim dv As New DataView
            dv = dt.AsDataView
            dv.Sort = "Survey_Depth Asc "
            dt = dv.ToTable

            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    Dim desc As String = String.Empty
                    Dim umType As UnitConvertor.UnitMeasurmentType

                    Select Case WellDefn.WellUom
                        Case "CustomUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Custom
                        Case "ImperialUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Imperial
                        Case "MetricUnits_Id"
                            umType = UnitConvertor.UnitMeasurmentType.Metric
                        Case "API_Units_Id"
                            umType = UnitConvertor.UnitMeasurmentType.API
                    End Select

                    If Not IsDBNull(row.Item("Survey_Depth")) Then
                        Dim newVal As Double
                        Dim lbl As String
                        _repository.Convertor.GetValue("Dir_Survey_StationSurvey_Depth", CDbl(row.Item("Survey_Depth")), umType, newVal)
                        lbl = _repository.Convertor.GetLabel("Dir_Survey_StationSurvey_Depth", umType)

                        desc = newVal.ToString("0.0") + " " + lbl
                    End If
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, "Depth: " + desc))


                    'pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, "Depth: " + CStr(row.Item("ParameterDescription"))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function



    Private Function getPlatformSlotParameters() As List(Of DatasetParameter)
        Dim pList As New List(Of DatasetParameter)
        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Platform_ID as 'ParameterKey',  'Platform Name: '  + Platform_Name as 'ParameterDescription' " &
            " FROM Platforms " &
            " ORDER BY Platform_Name"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                For Each row As DataRow In dt.Rows
                    pList.Add(New DatasetParameter(row.Item("ParameterKey").ToString, CStr(BaseClass.CToString(row.Item("ParameterDescription")))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pList

    End Function

    

    Public Function fillDCatPrimaryList() As List(Of DropdownCatPrimaryList)
        Dim pDCatPrimaryList As New List(Of DropdownCatPrimaryList)

        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT '00000000-0000-0000-0000-000000000000' As CatId, 'Show All' As CatName, 0 As CatSeqNo  UNION ALL "
            SQL = SQL & " SELECT CatId, CatName, CatSeqNo FROM LU_Cat_Primary ORDER BY CatSeqNo "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                'pDCatPrimaryList.Add(New DropdownCatPrimaryList("00000000-0000-0000-0000-000000000000", "Show All"))

                For Each row As DataRow In dt.Rows
                    pDCatPrimaryList.Add(New DropdownCatPrimaryList(row.Item("CatId").ToString(), CStr(BaseClass.CToString(row.Item("CatName")))))
                Next

            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pDCatPrimaryList

    End Function

    Public Function fillDCatMainList(ByVal CatPrimaryKey As String) As List(Of DropdownCatMainList)
        Dim pDCatMainList As New List(Of DropdownCatMainList)

        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT '00000000-0000-0000-0000-000000000000' As CatMainID, '00000000-0000-0000-0000-000000000000' As CatId, 'Show All' As CatMainName, 0 As CatMainSeqNo  UNION ALL "
            SQL = SQL & " SELECT CatMainID, CatId, CatMainName, CatMainSeqNo  FROM LU_Cat_Main WHERE CatId = " & BaseClass.SqlGUID(CatPrimaryKey) & "  ORDER BY CatMainSeqNo  "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                'pDCatMainList.Add(New DropdownCatMainList("00000000-0000-0000-0000-000000000000", "00000000-0000-0000-0000-000000000000", "Show All"))


                For Each row As DataRow In dt.Rows
                    pDCatMainList.Add(New DropdownCatMainList(row.Item("CatMainID").ToString(), row.Item("CatId").ToString(), CStr(BaseClass.CToString(row.Item("CatMainName")))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pDCatMainList

    End Function

    Public Function fillDCatMinorList(ByVal CatMainKey As String) As List(Of DropdownCatMinorList)
        Dim pDCatMinorList As New List(Of DropdownCatMinorList)

        Dim conn As New SqlClient.SqlConnection(_repository.dbConnectionString)
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT '00000000-0000-0000-0000-000000000000' As CatMinorID, '00000000-0000-0000-0000-000000000000' As CatMainId, 'Show All' As CatMinorName, 0 As CatMinorSeqNo  UNION ALL "
            SQL = SQL & " SELECT CatMinorID, CatMainId, CatMinorName, CatMinorSeqNo  FROM LU_Cat_Minor  WHERE CatMainId = " & BaseClass.SqlGUID(CatMainKey) & "  ORDER BY CatMinorSeqNo   "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            Dim dt As New DataTable
            dt.Load(reader)


            If dt.Rows.Count > 0 Then
                'pDCatMinorList.Add(New DropdownCatMinorList("00000000-0000-0000-0000-000000000000", "00000000-0000-0000-0000-000000000000", "Show All"))


                For Each row As DataRow In dt.Rows
                    pDCatMinorList.Add(New DropdownCatMinorList(row.Item("CatMinorID").ToString(), row.Item("CatMainId").ToString(), CStr(BaseClass.CToString(row.Item("CatMinorName")))))
                Next
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return pDCatMinorList

    End Function

    '--------------------------------------------------------------------------------------------------------------------------------------------
    'Add YFC 20130709
    '--------------------------------------------------------------------------------------------------------------------------------------------
    Public Function getSurveys(ByVal dbConnectionString As String, ByVal well_Id As String, ByVal hole_Id As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "Select Dir_Survey_ID, Survey_Name, Definitive_Survey From Dir_Survey_Hdr "
            SQL = SQL + "Where Well_Id = " & BaseClass.SqlGUID(well_Id) & " And Hole_Id = " & BaseClass.SqlGUID(hole_Id) & " "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    'Public Function getSurveysDefinitive(ByVal dbConnectionString As String, ByVal well_Id As String, ByVal hole_Id As String) As String
    '    Dim conn As New SqlClient.SqlConnection(dbConnectionString)
    '    Dim strSurveyId As String = String.Empty

    '    Try
    '        conn.Open()
    '        Dim SQL As String = String.Empty

    '        SQL = "Select Dir_Survey_ID From Dir_Survey_Hdr "
    '        SQL = SQL + "Where Well_Id = " & BaseClass.SqlGUID(well_Id) & " And Hole_Id = " & BaseClass.SqlGUID(hole_Id) & " And Definitive_Survey = 1 "

    '        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

    '        Dim reader As SqlDataReader
    '        reader = cmd.ExecuteReader()

    '        If reader.Read Then
    '            strSurveyId = reader("Dir_Survey_ID").ToString
    '        End If


    '        reader.Close()
    '        cmd.Dispose()
    '        conn.Close()
    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try

    '    Return strSurveyId
    'End Function

    'Add YFC 20131121 -- Add filter platform grafik
    Public Function getPlatform(ByVal dbConnectionString As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "Select Platform_ID, Platform_Name  From Platforms "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getUserSet(ByVal dbConnectionString As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "select UserSetId, UserSetName from LU_UserSet "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    

    Public Function getParameterLWDChart(ByVal dbConnectionString As String, ByVal holeId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT LWDHeader_ID as 'ParameterKey', 'Run #' + Convert(varchar(2),RunNo) as RunNo " &
                  " FROM LWD_Header" &
                  " WHERE Hole_ID = " & BaseClass.SqlGUID(holeId) &
                  " ORDER BY RunNo"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function GetRunDescriptionLWDChart(ByVal dbConnectionString As String, ByVal LwdHeaderId As String) As String
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable
        Dim runDescription As String = String.Empty

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT 'Run #' + Convert(varchar(2),RunNo) as RunNo " &
                  " FROM LWD_Header" &
                  " WHERE LWDHeader_ID = " & BaseClass.SqlGUID(LwdHeaderId) &
                  " ORDER BY RunNo"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)
            If dt.Rows.Count > 0 Then
                runDescription = dt.Rows(0)("RunNo").ToString
            End If


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return runDescription
    End Function

    'Add YFC 20230905 === Company Logo =============================
    Public Function GetCompanyLogo(ByVal dbConnectionString As String) As Object
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable
        Dim logo As Object = New Object()

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT TOP 1 LogoObject FROM Logos "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)
            If dt.Rows.Count > 0 Then
                logo = dt.Rows(0)("LogoObject")
            End If


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return logo
    End Function


    Public Function GetCompanyLogoWidh(ByVal dbConnectionString As String) As Integer
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable
        Dim logoWidth As Integer = 0

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT TOP 1 LogoWidth FROM Logos "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)
            If dt.Rows.Count > 0 Then
                logoWidth = CInt(dt.Rows(0)("LogoWidth"))
            End If


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return logoWidth
    End Function

    Public Function GetCompanyLogoHeight(ByVal dbConnectionString As String) As Integer
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable
        Dim logoHeight As Integer = 0

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = " SELECT TOP 1 LogoHeight FROM Logos "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)
            If dt.Rows.Count > 0 Then
                logoHeight = CInt(dt.Rows(0)("LogoHeight"))
            End If


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return logoHeight
    End Function
    'Add YFC 20230905 === Company Logo =============================

    Public Function getParameterWirelinePressureChart(ByVal dbConnectionString As String, ByVal holeId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Wireline_Run_Table.WRAuto as 'ParameterKey'"
            SQL += " ,'Suite '  + Suite + ' / Run ' + Run_Number as 'ParameterDescription' "
            SQL += " FROM Wireline_Header_Table, Wireline_Run_Table  "
            SQL += " WHERE HoleId = " & BaseClass.SqlGUID(holeId)
            SQL += " and (SELECT COUNT(*) FROM Wireline_Pressure_Data_Table "
            SQL += " WHERE Wireline_Pressure_Data_Table.WRAuto = Wireline_Run_Table.WRAuto ) > 0 "
            SQL += " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto "
            SQL += " ORDER BY Suite, Wireline_Run_Table.Seq"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function


    Public Function GetSuiteRunDescriptionWirelinePressureChart(ByVal dbConnectionString As String, ByVal WRAuto As String) As String
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable
        Dim runSuiteRunDescription As String = String.Empty

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Wireline_Run_Table.WRAuto as 'ParameterKey'"
            SQL += " ,'Suite '  + Suite + ' / Run ' + Run_Number as 'ParameterDescription' "
            SQL += " FROM Wireline_Header_Table, Wireline_Run_Table  "
            SQL += " WHERE Wireline_Run_Table.WRAuto = " & BaseClass.SqlGUID(WRAuto)
            SQL += " and (SELECT COUNT(*) FROM Wireline_Pressure_Data_Table "
            SQL += " WHERE Wireline_Pressure_Data_Table.WRAuto = Wireline_Run_Table.WRAuto ) > 0 "
            SQL += " AND Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAuto "
            SQL += " ORDER BY Suite, Wireline_Run_Table.Seq"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)
            If dt.Rows.Count > 0 Then
                runSuiteRunDescription = dt.Rows(0)("ParameterDescription").ToString
            End If


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return runSuiteRunDescription
    End Function

    Public Function getParameterWirelineLoggingChart(ByVal dbConnectionString As String, ByVal holeId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT WHAuto as 'ParameterKey',  'Suite '  + Suite as 'ParameterDescription' " &
               " FROM Wireline_Header_Table " &
               " WHERE HoleId = " & BaseClass.SqlGUID(holeId) &
               " ORDER BY Suite"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function GetSuiteDescriptionWirelineLoggingChart(ByVal dbConnectionString As String, ByVal WHAutoId As String) As String
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable
        Dim suiteDescription As String = String.Empty

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT 'Suite '  + Suite as 'ParameterDescription' " &
               " FROM Wireline_Header_Table " &
               " WHERE WHAuto = " & BaseClass.SqlGUID(WHAutoId) &
               " ORDER BY Suite"

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)
            If dt.Rows.Count > 0 Then
                suiteDescription = dt.Rows(0)("ParameterDescription").ToString
            End If


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return suiteDescription
    End Function

    Public Function getMudDate(ByVal dbConnectionString As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT WMAuto, convert(varchar(10),Date_Mud_Check,111) as Date_Mud_Check FROM Wireline_Mud_Table WHERE WHAuto='FE283E03-34D2-4576-B172-DEDA37DB26C3' "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function


    Public Function getSuiteAndMudDate(ByVal dbConnectionString As String, ByVal hole_Id As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Wireline_Header_Table.WHAuto, Wireline_Mud_Table.WMAuto "
            SQL = SQL + ", Wireline_Header_Table.Suite, convert(varchar(10),Wireline_Mud_Table.Date_Mud_Check,111) as Date_Mud_Check "
            SQL = SQL + "FROM (( Wireline_Header_Table Left Join (Select Distinct LLSourceId from Lessons_Learnt) L on Wireline_Header_Table.WHAuto = L.LLSourceId)  "
            SQL = SQL + "Left Join (Select Distinct SourceId from Linked_Docs) D on Wireline_Header_Table.WHAuto = D.SourceId)  "
            SQL = SQL + "Left Join Wireline_Mud_Table On Wireline_Mud_Table.WHAuto = Wireline_Header_Table.WHAuto "
            SQL = SQL + "WHERE HoleId = " & BaseClass.SqlGUID(hole_Id) & "  "
            SQL = SQL + "ORDER BY  Suite, Dates "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    'Public Function getRunPressure(ByVal dbConnectionString As String, ByVal hole_Id As String) As DataTable
    '    Dim conn As New SqlClient.SqlConnection(dbConnectionString)
    '    Dim dt As New DataTable

    '    'And (Tool_String LIKE '%MDT%') OR (Tool_String LIKE '%RCI%') OR (Tool_String LIKE '%RDT%')
    '    'And (SELECT COUNT(*) FROM Wireline_Pressure_Data_Table WHERE WRAuto=Wireline_Run_Table.WRAuto) > 0

    '    Try
    '        conn.Open()
    '        Dim SQL As String = String.Empty

    '        SQL = "SELECT Wireline_Run_Table.WRAuto, 'Suite: ' + Wireline_Header_Table.Suite + ', Run: ' + Wireline_Run_Table.Run_Number + ', Tool String: ' + Wireline_Run_Table.Tool_String As Description "
    '        SQL = SQL + "FROM (Wireline_Header_Table INNER JOIN Wireline_Run_Table ON  Wireline_Header_Table.WHAuto = Wireline_Run_Table.WHAuto)  "
    '        SQL = SQL + "WHERE Wireline_Header_Table.HoleID = " & BaseClass.SqlGUID(hole_Id) & " "
    '        SQL = SQL + "ORDER BY Wireline_Header_Table.Suite, Wireline_Run_Table.Seq, Wireline_Run_Table.Run_Number "

    '        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

    '        Dim reader As SqlDataReader
    '        reader = cmd.ExecuteReader()

    '        dt.Load(reader)


    '        reader.Close()
    '        cmd.Dispose()
    '        conn.Close()
    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try

    '    Return dt
    'End Function

    ''YFC 20160115 ========= REMARK == ORIGINAL
    'Public Function getDataGeomin(ByVal dbConnectionString As String, ByVal hole_Id As String) As DataTable
    '    Dim conn As New SqlClient.SqlConnection(dbConnectionString)
    '    Dim dt As New DataTable

    '    Try
    '        conn.Open()
    '        Dim SQL As String = String.Empty

    '        SQL = "select B.WFTIRAuto, A.Source, A.Name, A.FromDepth, A.ToDepth from "
    '        SQL += "(select A.CCAuto as FOAuto, 'Coring' as Source, 'Coring' as Name, A.Chip_Depth as FromDepth, null as ToDepth, A.Comments, B.HoleID  from Core_Chips_Table A inner join Core_Header_Table B on A.CHAuto = B.CHAuto "
    '        SQL += "union all "
    '        SQL += "select CDAuto as FOAuto, 'Cuttings' as Source, 'Cuttings' as Name, Interval_Top_Depth as FromDepth, Interval_Bottom_Depth as ToDepth, Comments, HoleID From Cuttings_Description_Header_Table "
    '        SQL += "union all "
    '        SQL += "select A.SWCAuto as FOAuto, 'P-SWC' as Source, 'P-SWC' as Name, A.SWC_Depth as FromDepth, null as ToDepth, A.Comments, C.HoleID from SWC_Shot_Table A "
    '        SQL += "inner join Wireline_Run_Table B ON A.WRAuto = B.WRAuto "
    '        SQL += "inner join Wireline_Header_Table C ON B.WHAuto = C.WHAuto "
    '        SQL += "union all "
    '        SQL += "select A.MCAuto as FOAuto, 'R-SWC' as Source, 'R-SWC' as Name, A.core_depth as FromDepth, null as ToDepth, A.comments, C.HoleID  from tblMcores A "
    '        SQL += "inner join Wireline_Run_Table B ON A.WRAUto = B.WRAuto "
    '        SQL += "inner join Wireline_Header_Table C ON B.WHAuto = C.WHAuto "
    '        SQL += "union all "
    '        SQL += "select FOAuto, 'Other' as Source, Name, FromDepth, ToDepth, Comments, HoleId from FTiR_Other) a	 "
    '        SQL += "inner join FTiR_Sample B on A.FOAuto = B.SourceId "
    '        SQL += "where  A.HoleId = " & BaseClass.SqlGUID(hole_Id) & " "
    '        SQL += "order by A.FromDepth "

    '        'SQL = "Select FOAuto, FromDepth, ToDepth From FTiR_Other Where HoleId = " & BaseClass.SqlGUID(hole_Id) & " Order By FromDepth ASC "

    '        Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

    '        Dim reader As SqlDataReader
    '        reader = cmd.ExecuteReader()

    '        dt.Load(reader)


    '        reader.Close()
    '        cmd.Dispose()
    '        conn.Close()
    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try

    '    Return dt
    'End Function
    ''YFC 20160115 ========= REMARK == ORIGINAL

    'YFC 20210831 ==== REVISI LOAD DATA FTIR_DATAALL
    Public Function getDataGeomin(ByVal dbConnectionString As String, ByVal hole_Id As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "select  b.WFTIRAuto, a.Source, a.Name, a.FromDepth, a.ToDepth from "
            SQL += "FTiR_DataAll a inner join ftir_sample b on b.SourceId  = a.FDAAuto  "
            SQL += "where a.HoleId = " & BaseClass.SqlGUID(hole_Id) & " and not b.WFTIRAuto is null "
            SQL += "order by a.ToDepth asc "
            
            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
            End Try

        Return dt
    End Function
    'YFC 20210831 ==== REVISI LOAD DATA FTIR_DATAALL

    Public Function getSuitePressure(ByVal dbConnectionString As String, ByVal hole_Id As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "Select WHAuto, Suite from Wireline_Header_Table Where HoleId = " & BaseClass.SqlGUID(hole_Id) & " Order By Suite ASC "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getRunPressure(ByVal dbConnectionString As String, ByVal suite_Id As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "Select WRAuto, Run_Number + ' - ' + Tool_String as Description  from Wireline_Run_Table Where WHAuto = " & BaseClass.SqlGUID(suite_Id) & " Order By Run_Number "


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getViewPressure(ByVal dbConnectionString As String, ByVal run_Id As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT  WLPView.PVAuto, Descr "
            SQL = SQL + "FROM WLPView INNER JOIN tblSecurity_User ON WLPView.UserID=tblSecurity_User.Sec_User  "
            SQL = SQL + "WHERE WRAuto=" & BaseClass.SqlGUID(run_Id) & " Order By Descr ASC "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getView(ByVal dbConnectionString As String, ByVal viewId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "select Descr from WLPView where PVAuto =  " & BaseClass.SqlGUID(viewId) & "  "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getViewPlot(ByVal dbConnectionString As String, ByVal viewId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "select PVPAuto, XAxisID, YAxisID, LegendFontID, LegendBackground, LegendBorderColor, LegendOffsetX, LegendOffsetY, LegendHAlign, LegendVAlign, " _
                    & " ShowLegend, ShowInterceptPoints, ShowInterceptDepth, ChartLabelFontID, ChartBackground, ChartLabel, ShowChartLabel, " _
                    & " LabelBorder, LabelBackground, LabelHAlign, LabelVAlign,  LabelOffsetX, LabelOffsetY, ShowLabel, " _
                    & " LabelTextFontID, LabelText, LabelTextMask, LabelTitleFontID, LabelTitle, LabelTitleMask, " _
                    & " LabelSubTitleFontID, LabelSubTitle, LabelSubTitleMask  from WLPView_Plot where PVAuto =  " & BaseClass.SqlGUID(viewId) & "  "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getViewAxist(ByVal dbConnectionString As String, ByVal axistId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "select AxisMax, AxisMin, Unit, MinorUnit, ShowGridlines, ShowMinorGridlines, ShowScale, ReverseAxis, " _
                    & " AxisColor, AxisLineStyle, AxisTickMark, Decimals, LogScale, MinorAxisColor, MinorAxisLineStyle from WLPView_PlotAxis where PVAxAuto =  " & BaseClass.SqlGUID(axistId) & "  "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getViewSeries(ByVal dbConnectionString As String, ByVal axistId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "select PVSAuto, SeriesID, DataLabelContents, DataLabelFontID, DataLabelHzPos, DataLabelVtPos, LineColor, LineSize, LineStyle, Locked, MarkerBorder, " _
                    & " MarkerBorderColor, ScaleMaxX, ScaleMinX, ScaleXReverse,  SeriesLabel, SeriesShape, SeriesShapeColor, SeriesShapeSize, ShowDataLabel, ShowInLegend, " _
                    & " ShowLine, ShowMarkers, ShowTrendLine, SpecialSeries, TrendA_X, TrendA_Y, TrendB_X, TrendB_Y, TrendForecastBack, TrendForecastFore, TrendLineColor, " _
                    & " TrendLineLabel, TrendLineSize, Visible, CanShift, ShiftDepth, ShiftPressure from WLPView_PlotSeries where PVPAuto =  " & BaseClass.SqlGUID(axistId) & "  "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getViewFonts(ByVal dbConnectionString As String, ByVal fontId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "Select FontName, FontSize, FontColor, IsBold, IsItalic, IsUnderline, IsStrikethru from WLPView_Fonts where pvfAuto =  " & BaseClass.SqlGUID(fontId) & "  "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getViewAllXML(ByVal dbConnectionString As String, ByVal viewId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Xml FROM WLPView_Attribute Where PVAuto =  " & BaseClass.SqlGUID(viewId) & "  "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getViewAllMineralogyPlot(ByVal dbConnectionString As String, ByVal holeId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT WLPView.PVAuto, WLPView.Descr as Descr   " _
                    & " FROM WLPView " _
                        & "INNER JOIN WLPView_Attribute ON WLPView.PVAuto = WLPView_Attribute.PVAuto " _
                        & "INNER JOIN WLPView_DataRun ON WLPView.PVAuto = WLPView_DataRun.PVAuto " _
                    & " Where WLPView_Attribute.GraphType = 2 AND WLPView_DataRun.DataID = " & BaseClass.SqlGUID(holeId) & " Order By WLPView.Descr ASC " '" AND UserID = " & BaseClass.SqlGUID(user_id) & " Order By WLPView.Descr ASC "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getFirstMineralogyPlot(ByVal dbConnectionString As String, ByVal holeId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Top 1 WLPView.PVAuto " _
                    & " FROM WLPView " _
                        & "INNER JOIN WLPView_Attribute ON WLPView.PVAuto = WLPView_Attribute.PVAuto " _
                        & "INNER JOIN WLPView_DataRun ON WLPView.PVAuto = WLPView_DataRun.PVAuto " _
                    & " Where WLPView_Attribute.GraphType = 2 AND WLPView_DataRun.DataID = " & BaseClass.SqlGUID(holeId) & " AND WLPView.Definitive = 1 Order By WLPView.Descr ASC " '" AND UserID = " & BaseClass.SqlGUID(user_id) & " Order By WLPView.Descr ASC "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getViewAllOrganicPlot(ByVal dbConnectionString As String, ByVal holeId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT WLPView.PVAuto, WLPView.Descr as Descr   " _
                    & " FROM WLPView " _
                        & "INNER JOIN WLPView_Attribute ON WLPView.PVAuto = WLPView_Attribute.PVAuto " _
                        & "INNER JOIN WLPView_DataRun ON WLPView.PVAuto = WLPView_DataRun.PVAuto " _
                    & " Where WLPView_Attribute.GraphType = 3 AND WLPView_DataRun.DataID = " & BaseClass.SqlGUID(holeId) & " Order By WLPView.Descr ASC " '" AND UserID = " & BaseClass.SqlGUID(user_id) & " Order By WLPView.Descr ASC "


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getFirstOrganicPlot(ByVal dbConnectionString As String, ByVal holeId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Top 1 WLPView.PVAuto " _
                    & " FROM WLPView " _
                        & "INNER JOIN WLPView_Attribute ON WLPView.PVAuto = WLPView_Attribute.PVAuto " _
                        & "INNER JOIN WLPView_DataRun ON WLPView.PVAuto = WLPView_DataRun.PVAuto " _
                    & " Where WLPView_Attribute.GraphType = 3 AND WLPView_DataRun.DataID = " & BaseClass.SqlGUID(holeId) & " AND WLPView.Definitive = 1  Order By WLPView.Descr ASC " '" AND UserID = " & BaseClass.SqlGUID(user_id) & " Order By WLPView.Descr ASC "


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function


    'YFC 20160118
    Public Function getViewAllTDC(ByVal dbConnectionString As String, ByVal holeId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT WLPView.PVAuto, WLPView.Descr as Descr   " _
                    & " FROM WLPView " _
                        & "INNER JOIN WLPView_Attribute ON WLPView.PVAuto = WLPView_Attribute.PVAuto " _
                        & "INNER JOIN WLPView_DataRun ON WLPView.PVAuto = WLPView_DataRun.PVAuto " _
                    & " Where WLPView_Attribute.GraphType = 1 AND WLPView_DataRun.DataID = " & BaseClass.SqlGUID(holeId) & " Order By WLPView.Descr ASC " '" AND UserID = " & BaseClass.SqlGUID(user_id) & " Order By WLPView.Descr ASC "


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    Public Function getFirstTDC(ByVal dbConnectionString As String, ByVal holeId As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Top 1 WLPView.PVAuto " _
                    & " FROM WLPView " _
                        & "INNER JOIN WLPView_Attribute ON WLPView.PVAuto = WLPView_Attribute.PVAuto " _
                        & "INNER JOIN WLPView_DataRun ON WLPView.PVAuto = WLPView_DataRun.PVAuto " _
                    & " Where WLPView_Attribute.GraphType = 1 AND WLPView_DataRun.DataID = " & BaseClass.SqlGUID(holeId) & " AND WLPView.Definitive = 1  Order By WLPView.Descr ASC " '" AND UserID = " & BaseClass.SqlGUID(user_id) & " Order By WLPView.Descr ASC "


            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function



    Public Function getViewAllPressure(ByVal dbConnectionString As String, ByVal hole_Id As String, ByVal user_id As String) As DataTable
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim dt As New DataTable

        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT WLPView.PVAuto, 'Suite: ' + Wireline_Header_Table.Suite + ', Run: ' + Wireline_Run_Table.Run_Number + ' - ' +  Descr as Descr   " _
                    & "  FROM WLPView " _
                        & " INNER JOIN tblSecurity_User ON WLPView.UserID=tblSecurity_User.Sec_User " _
                        & " INNER JOIN Wireline_Run_Table ON WLPView.WRAuto = Wireline_Run_Table.WRAuto " _
                        & " INNER JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAUto " _
                    & " Where Wireline_Header_Table.HoleId = " & BaseClass.SqlGUID(hole_Id) & " AND UserID = " & BaseClass.SqlGUID(user_id) & " Order By Wireline_Header_Table.Suite ASC, Wireline_Run_Table.Run_Number ASC,  WLPView.Descr ASC "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            dt.Load(reader)


            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return dt
    End Function

    'Public Function getAllWell(ByRef UserId As String, ByVal dbConnectionString As String) As DataTable
    '    Dim pList As New List(Of DatasetParameter)
    '    Dim dt As DataTable = createProjectParameterDT()
    '    Dim dtProject As DataTable = getProjectAll(UserId, dbConnectionString, Nothing)
    '    Dim countRowsSideTrack As Integer = 0
    '    Dim dtSideTrack As DataTable
    '    Dim seq As Integer = 0
    '    Dim holeID As String = String.Empty
    '    Dim space As String

    '    Try
    '        Dim guidHoleID As Guid = Guid.Empty
    '        For intI As Integer = 0 To dtProject.Rows.Count - 1
    '            If guidHoleID <> Guid.Parse(dtProject(intI)("HoleID").ToString()) Then
    '                guidHoleID = Guid.Parse(dtProject(intI)("HoleID").ToString())

    '                dt = addRow(seq, intI, dtProject, dt)
    '                seq = seq + 1

    '                holeID = dtProject.Rows(intI)("HoleID").ToString()
    '                countRowsSideTrack = getCountSideTrack(dtProject.Rows(intI)("WellID").ToString(), dbConnectionString)
    '                If countRowsSideTrack > 0 Then
    '                    space = "     "
    '                    For intJ As Integer = 0 To countRowsSideTrack - 1
    '                        dtSideTrack = New DataTable()
    '                        dtSideTrack = getSideTrack(holeID, dbConnectionString)

    '                        If dtSideTrack.Rows.Count > 0 Then
    '                            dt = addRow(seq, 0, dtSideTrack, dt, space)
    '                            seq = seq + 1

    '                            holeID = dtSideTrack.Rows(0)("HoleID").ToString()
    '                            space = space + "     "
    '                        End If
    '                    Next
    '                End If
    '            End If
    '        Next

    '        Dim dv As DataView = dt.DefaultView
    '        dv.Sort = "Seq ASC"
    '        dt = dv.ToTable()

    '    Catch ex As Exception
    '        Throw New Exception("Detail Error: " & ex.Message, ex)
    '    End Try

    '    Return dt
    'End Function

    Public Function getSuiteRunKeyPressure(ByVal dbConnectionString As String, ByVal view_id As String) As String
        Dim conn As New SqlClient.SqlConnection(dbConnectionString)
        Dim str As String = String.Empty

        If view_id = String.Empty Then
            view_id = Guid.Empty.ToString()
        End If
        Try
            conn.Open()
            Dim SQL As String = String.Empty

            SQL = "SELECT Wireline_Header_Table.WHAUto, Wireline_Run_Table.WRAuto   " _
                    & "  FROM WLPView " _
                        & " INNER JOIN tblSecurity_User ON WLPView.UserID=tblSecurity_User.Sec_User " _
                        & " INNER JOIN Wireline_Run_Table ON WLPView.WRAuto = Wireline_Run_Table.WRAuto " _
                        & " INNER JOIN Wireline_Header_Table ON Wireline_Run_Table.WHAuto = Wireline_Header_Table.WHAUto " _
                    & " Where WLPView.PVAuto = " & BaseClass.SqlGUID(view_id) & " Order By Wireline_Header_Table.Suite ASC, Wireline_Run_Table.Run_Number ASC "

            Dim cmd As SqlClient.SqlCommand = New SqlClient.SqlCommand(SQL, conn)

            Dim reader As SqlDataReader
            reader = cmd.ExecuteReader()

            If reader.Read Then
                str = "Suite=" & reader("WHAUto").ToString & Chr(13) & "Run=" & reader("WRAuto").ToString & Chr(13)
            End If

            reader.Close()
            cmd.Dispose()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("Detail Error: " & ex.Message, ex)
        End Try

        Return str
    End Function

    '--------------------------------------------------------------------------------------------------------------------------------------------

End Class
