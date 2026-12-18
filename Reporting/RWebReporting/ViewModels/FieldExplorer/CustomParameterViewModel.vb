Imports RWebObjects
Imports System.Data.SqlClient
Imports System.Data
Imports RWebReporting.TextUtility

Namespace ViewModels.FieldExplorer
    Public Class CustomParameterViewModel
        Inherits ViewModelBase

        Private _ddCustomParameter As String = String.Empty

        Private _listBoxList1 As IList(Of FillListBoxList)
        'Private _listBoxKey1 As String = String.Empty
        'Private _listBoxCheckBox1 As Boolean
        'Public Shared ArrayKey As List(Of String)



        Private WithEvents _eventListBoxList1 As FillListBoxList


        Private _ddParameterList1 As IList(Of DropdownParameterList1)
        Private _ddParameterList2 As IList(Of DropdownParameterList2)
        Private _ddParameterList3 As IList(Of DropdownParameterList3)
        Private _ddParameterList4 As IList(Of DropdownParameterList4)
        Private _ddParameterList5 As IList(Of DropdownParameterList5)
        Private _ddParameterList6 As IList(Of DropdownParameterList6)

        Private _ddParameterKey1 As String = String.Empty
        Private _ddParameterKey2 As String = String.Empty
        Private _ddParameterKey3 As String = String.Empty
        Private _ddParameterKey4 As String = String.Empty
        Private _ddParameterKey5 As String = String.Empty
        Private _ddParameterKey6 As String = String.Empty

        Private _custom1 As String = String.Empty
        Private _custom2 As String = String.Empty
        Private _custom3 As String = String.Empty
        Private _custom4 As String = String.Empty
        Private _custom5 As String = String.Empty
        Private _custom6 As String = String.Empty
        'Private _custom7 As String = String.Empty
        Private _custom8 As String = String.Empty
        Private _custom9 As String = String.Empty
        Private _custom10 As String = String.Empty
        Private _custom11 As String = String.Empty
        Private _custom12 As String = String.Empty

        Private _visible1 As Visibility
        Private _visible2 As Visibility
        Private _visible3 As Visibility
        Private _visible4 As Visibility
        Private _visible5 As Visibility
        Private _visible6 As Visibility
        'Private _visible7 As Visibility
        Private _visible8 As Visibility
        Private _visible9 As Visibility
        Private _visible10 As Visibility
        Private _visible11 As Visibility
        Private _visible12 As Visibility
        
        Private _height1 As String = String.Empty
        Private _height2 As String = String.Empty
        Private _height3 As String = String.Empty
        Private _height4 As String = String.Empty
        Private _height5 As String = String.Empty
        Private _height6 As String = String.Empty
        Private _height7 As String = String.Empty
        Private _height8 As String = String.Empty
        Private _height9 As String = String.Empty
        Private _height10 As String = String.Empty
        Private _height11 As String = String.Empty
        Private _height12 As String = String.Empty

        Private _width7 As String = String.Empty

        Private _ischecked1 As Boolean
        Private _ischecked2 As Boolean
        Private _ischecked3 As Boolean
        Private _ischecked4 As Boolean
        
        Public customParameterTextOriginal As String = String.Empty
        Public customTypeKeyOriginal As String = String.Empty
        Private _isCheckedList1 As Boolean


        'Add YFC 20160111
        Private _heightSource1 As String = String.Empty
        Private _visibleSource1 As Visibility
        Private _heightSource2 As String = String.Empty
        Private _visibleSource2 As Visibility
        Private _isCheckedSource1 As Boolean
        Private _isCheckedSource2 As Boolean
        Private _isCheckedSource3 As Boolean
        Private _isCheckedSource4 As Boolean
        Private _isCheckedSource5 As Boolean
        Private _isCheckedSource6 As Boolean


        Private _heightMineralogy1 As String = String.Empty
        Private _visibleMineralogy1 As Visibility
        Private _heightMineralogy2 As String = String.Empty
        Private _visibleMineralogy2 As Visibility
        Private _isCheckedMineralogy1 As Boolean
        Private _isCheckedMineralogy2 As Boolean
        Private _isCheckedMineralogy3 As Boolean
        Private _isCheckedMineralogy4 As Boolean
        Private _isCheckedMineralogy5 As Boolean
        Private _isCheckedMineralogy6 As Boolean
        Private _isCheckedMineralogy7 As Boolean
        Private _isCheckedMineralogy8 As Boolean
        Private _isCheckedMineralogy9 As Boolean
        Private _isCheckedMineralogy10 As Boolean
        Private _isCheckedMineralogy11 As Boolean
        Private _isCheckedMineralogy12 As Boolean

        Private _heightOrganics1 As String = String.Empty
        Private _visibleOrganics1 As Visibility
        Private _heightOrganics2 As String = String.Empty
        Private _visibleOrganics2 As Visibility
        Private _isCheckedOrganics1 As Boolean
        Private _isCheckedOrganics2 As Boolean
        Private _isCheckedOrganics3 As Boolean


        Private _ddParameterDataList As IList(Of DropdownDataParameterList)
        'Private _ddParameterDataKey As String = String.Empty
        Private _dataHeight As String = String.Empty
        Private _dataVisible As Visibility
        Private _dataLabelHeight As String = String.Empty
        Private _dataLabelVisible As Visibility


        'Private _checkedKey As String
        'Private _checkedName As String
        'Private _isCheckedList As Boolean




        Private Function getLabelDescription(ByVal CustomLabel As String) As String

            Dim labelDesc As String = String.Empty
            Select Case CustomLabel
                Case "Platform"
                    labelDesc = "Type"
                Case "PlatformName"
                    labelDesc = "Platform Name"

                Case "Show6AMSeries"
                    labelDesc = "Show 6 AM series"
                Case "ShowMidnightSeries"
                    labelDesc = "Show Midnight series"
                Case "ShowLessonsSeries"
                    labelDesc = "Show Lessons series"
                Case "ShowAllLabels"
                    labelDesc = "Show all labels"

                Case "GraphTypeName"
                    labelDesc = "Graph type"
                Case "GraphSurveyName"
                    labelDesc = "Graph Survey name"
                Case "UserSetName"
                    labelDesc = "User Set name"
                Case "Formation"
                    labelDesc = "Formation"
                Case "Point"
                    labelDesc = "Point"
                Case "LockAspect"
                    labelDesc = "Lock aspect"

                Case "PlotType"
                    labelDesc = "Plot type"
                Case "BHT"
                    labelDesc = "BHT"
                Case "PlotTemp"
                    labelDesc = "Plot Temp"
                Case "Normalize"
                    labelDesc = "Normalize"

                Case "DateMud"
                    labelDesc = "Mud Date"

                Case "NormalizeCalc"
                    labelDesc = "Normalize Calculate"

                    'YFC 20150218
                Case "UserSet"
                    labelDesc = "User Set"

                Case "SuiteandRun"
                    labelDesc = "Suite and Run"
                    'Case "Suite"
                    '    labelDesc = "Suite"
                    'Case "Run"
                    '    labelDesc = "Run"
                    'Case "View"
                    '    labelDesc = "View"

            End Select

            Return labelDesc
        End Function

        Public Property ListBoxList1 As IList(Of FillListBoxList)
            Get
                Return _listBoxList1
            End Get
            Set(ByVal value As IList(Of FillListBoxList))
                _listBoxList1 = value

                NotifyPropertyChanged("ListBoxList1")
            End Set
        End Property

        Public Property DDParameterList1 As IList(Of DropdownParameterList1)
            Get
                Return _ddParameterList1
            End Get
            Set(ByVal value As IList(Of DropdownParameterList1))
                _ddParameterList1 = value
                NotifyPropertyChanged("DDParameterList1")
            End Set
        End Property

        Public Property DDParameterList2 As IList(Of DropdownParameterList2)
            Get
                Return _ddParameterList2
            End Get
            Set(ByVal value As IList(Of DropdownParameterList2))
                _ddParameterList2 = value
                NotifyPropertyChanged("DDParameterList2")
            End Set
        End Property

        Public Property DDParameterList3 As IList(Of DropdownParameterList3)
            Get
                Return _ddParameterList3
            End Get
            Set(ByVal value As IList(Of DropdownParameterList3))
                _ddParameterList3 = value
                NotifyPropertyChanged("DDParameterList3")
            End Set
        End Property

        Public Property DDParameterList4 As IList(Of DropdownParameterList4)
            Get
                Return _ddParameterList4
            End Get
            Set(ByVal value As IList(Of DropdownParameterList4))
                _ddParameterList4 = value
                NotifyPropertyChanged("DDParameterList4")
            End Set
        End Property

        Public Property DDParameterList5 As IList(Of DropdownParameterList5)
            Get
                Return _ddParameterList5
            End Get
            Set(ByVal value As IList(Of DropdownParameterList5))
                _ddParameterList5 = value
                NotifyPropertyChanged("DDParameterList5")
            End Set
        End Property

        Public Property DDParameterList6 As IList(Of DropdownParameterList6)
            Get
                Return _ddParameterList6
            End Get
            Set(ByVal value As IList(Of DropdownParameterList6))
                _ddParameterList6 = value
                NotifyPropertyChanged("DDParameterList6")
            End Set
        End Property

        
        Public Property DDParameterKey1 As String
            Get
                Return _ddParameterKey1
            End Get
            Set(ByVal value As String)
                _ddParameterKey1 = value
                DDCustomParameter = getCustomParameterText(value, 1)
                'FillListBoxList.DDCustomParameter = DDCustomParameter
                NotifyPropertyChanged("DDParameterKey1")
            End Set
        End Property

        Public Property DDParameterKey2 As String
            Get
                Return _ddParameterKey2
            End Get
            Set(ByVal value As String)
                _ddParameterKey2 = value
                DDCustomParameter = getCustomParameterText(value, 2)
                'FillListBoxList.DDCustomParameter = DDCustomParameter
                NotifyPropertyChanged("DDParameterKey2")
             End Set
        End Property

        Public Property DDParameterKey3 As String
            Get
                Return _ddParameterKey3
            End Get
            Set(ByVal value As String)
                _ddParameterKey3 = value
                DDCustomParameter = getCustomParameterText(value, 3)
                'FillListBoxList.DDCustomParameter = DDCustomParameter
                NotifyPropertyChanged("DDParameterKey3")
            End Set
        End Property

        Public Property DDParameterKey4 As String
            Get
                Return _ddParameterKey4
            End Get
            Set(ByVal value As String)
                _ddParameterKey4 = value
                DDCustomParameter = getCustomParameterText(value, 4)
                'FillListBoxList.DDCustomParameter = DDCustomParameter
                NotifyPropertyChanged("DDParameterKey4")
            End Set
        End Property

        Public Property DDParameterKey5 As String
            Get
                Return _ddParameterKey5
            End Get
            Set(ByVal value As String)
                _ddParameterKey5 = value
                DDCustomParameter = getCustomParameterText(value, 5, _ischecked1)
                'FillListBoxList.DDCustomParameter = DDCustomParameter
                NotifyPropertyChanged("DDParameterKey5")
            End Set
        End Property

        Public Property DDParameterKey6 As String
            Get
                Return _ddParameterKey6
            End Get
            Set(ByVal value As String)
                _ddParameterKey6 = value
                DDCustomParameter = getCustomParameterText(value, 6)
                'FillListBoxList.DDCustomParameter = DDCustomParameter
                NotifyPropertyChanged("DDParameterKey6")
            End Set
        End Property


        Public Property Custom1 As String
            Get
                Return _custom1
            End Get
            Set(ByVal value As String)
                _custom1 = value
                NotifyPropertyChanged("Custom1")
            End Set
        End Property

        Public Property Custom2 As String
            Get
                Return _custom2
            End Get
            Set(ByVal value As String)
                _custom2 = value
                NotifyPropertyChanged("Custom2")
            End Set
        End Property

        Public Property Custom3 As String
            Get
                Return _custom3
            End Get
            Set(ByVal value As String)
                _custom3 = value
                NotifyPropertyChanged("Custom3")
            End Set
        End Property

        Public Property Custom4 As String
            Get
                Return _custom4
            End Get
            Set(ByVal value As String)
                _custom4 = value
                NotifyPropertyChanged("Custom4")
            End Set
        End Property

        Public Property Custom5 As String
            Get
                Return _custom5
            End Get
            Set(ByVal value As String)
                _custom5 = value
                NotifyPropertyChanged("Custom5")
            End Set
        End Property

        Public Property Custom6 As String
            Get
                Return _custom6
            End Get
            Set(ByVal value As String)
                _custom6 = value
                NotifyPropertyChanged("Custom6")
            End Set
        End Property

        'Public Property Custom7 As String
        '    Get
        '        Return _custom7
        '    End Get
        '    Set(ByVal value As String)
        '        _custom7 = value
        '        NotifyPropertyChanged("Custom7")
        '    End Set
        'End Property

        Public Property Custom8 As String
            Get
                Return _custom8
            End Get
            Set(ByVal value As String)
                _custom8 = value
                NotifyPropertyChanged("Custom8")
            End Set
        End Property

        Public Property Custom9 As String
            Get
                Return _custom9
            End Get
            Set(ByVal value As String)
                _custom9 = value
                NotifyPropertyChanged("Custom9")
            End Set
        End Property

        Public Property Custom10 As String
            Get
                Return _custom10
            End Get
            Set(ByVal value As String)
                _custom10 = value
                NotifyPropertyChanged("Custom10")
            End Set
        End Property

        Public Property Custom11 As String
            Get
                Return _custom11
            End Get
            Set(ByVal value As String)
                _custom11 = value
                NotifyPropertyChanged("Custom11")
            End Set
        End Property

        Public Property Custom12 As String
            Get
                Return _custom12
            End Get
            Set(ByVal value As String)
                _custom12 = value
                NotifyPropertyChanged("Custom12")
            End Set
        End Property
        

        Public Property Visible1 As Visibility
            Get
                Return _visible1
            End Get
            Set(ByVal value As Visibility)
                _visible1 = value
                NotifyPropertyChanged("Visible1")
            End Set
        End Property

        Public Property Visible2 As Visibility
            Get
                Return _visible2
            End Get
            Set(ByVal value As Visibility)
                _visible2 = value
                NotifyPropertyChanged("Visible2")
            End Set
        End Property

        Public Property Visible3 As Visibility
            Get
                Return _visible3
            End Get
            Set(ByVal value As Visibility)
                _visible3 = value
                NotifyPropertyChanged("Visible3")
            End Set
        End Property

        Public Property Visible4 As Visibility
            Get
                Return _visible4
            End Get
            Set(ByVal value As Visibility)
                _visible4 = value
                NotifyPropertyChanged("Visible4")
            End Set
        End Property

        Public Property Visible5 As Visibility
            Get
                Return _visible5
            End Get
            Set(ByVal value As Visibility)
                _visible5 = value
                NotifyPropertyChanged("Visible5")
            End Set
        End Property

        Public Property Visible6 As Visibility
            Get
                Return _visible6
            End Get
            Set(ByVal value As Visibility)
                _visible6 = value
                NotifyPropertyChanged("Visible6")
            End Set
        End Property

        'Public Property Visible7 As Visibility
        '    Get
        '        Return _visible7
        '    End Get
        '    Set(ByVal value As Visibility)
        '        _visible7 = value
        '        NotifyPropertyChanged("Visible7")
        '    End Set
        'End Property

        Public Property Visible8 As Visibility
            Get
                Return _visible8
            End Get
            Set(ByVal value As Visibility)
                _visible8 = value
                NotifyPropertyChanged("Visible8")
            End Set
        End Property

        Public Property Visible9 As Visibility
            Get
                Return _visible9
            End Get
            Set(ByVal value As Visibility)
                _visible9 = value
                NotifyPropertyChanged("Visible9")
            End Set
        End Property

        Public Property Visible10 As Visibility
            Get
                Return _visible10
            End Get
            Set(ByVal value As Visibility)
                _visible10 = value
                NotifyPropertyChanged("Visible10")
            End Set
        End Property

        Public Property Visible11 As Visibility
            Get
                Return _visible11
            End Get
            Set(ByVal value As Visibility)
                _visible11 = value
                NotifyPropertyChanged("Visible11")
            End Set
        End Property

        Public Property Visible12 As Visibility
            Get
                Return _visible12
            End Get
            Set(ByVal value As Visibility)
                _visible12 = value
                NotifyPropertyChanged("Visible12")
            End Set
        End Property


        Public Property Height1 As String
            Get
                Return _height1
            End Get
            Set(ByVal value As String)
                _height1 = value
                NotifyPropertyChanged("Height1")
            End Set
        End Property

        Public Property Height2 As String
            Get
                Return _height2
            End Get
            Set(ByVal value As String)
                _height2 = value
                NotifyPropertyChanged("Height2")
            End Set
        End Property

        Public Property Height3 As String
            Get
                Return _height3
            End Get
            Set(ByVal value As String)
                _height3 = value
                NotifyPropertyChanged("Height3")
            End Set
        End Property

        Public Property Height4 As String
            Get
                Return _height4
            End Get
            Set(ByVal value As String)
                _height4 = value
                NotifyPropertyChanged("Height4")
            End Set
        End Property

        Public Property Height5 As String
            Get
                Return _height5
            End Get
            Set(ByVal value As String)
                _height5 = value
                NotifyPropertyChanged("Height5")
            End Set
        End Property

        Public Property Height6 As String
            Get
                Return _height6
            End Get
            Set(ByVal value As String)
                _height6 = value
                NotifyPropertyChanged("Height6")
            End Set
        End Property

        Public Property Height7 As String
            Get
                Return _height7
            End Get
            Set(ByVal value As String)
                _height7 = value
                NotifyPropertyChanged("Height7")
            End Set
        End Property

        Public Property Height8 As String
            Get
                Return _height8
            End Get
            Set(ByVal value As String)
                _height8 = value
                NotifyPropertyChanged("Height8")
            End Set
        End Property

        Public Property Height9 As String
            Get
                Return _height9
            End Get
            Set(ByVal value As String)
                _height9 = value
                NotifyPropertyChanged("Height9")
            End Set
        End Property

        Public Property Height10 As String
            Get
                Return _height10
            End Get
            Set(ByVal value As String)
                _height10 = value
                NotifyPropertyChanged("Height10")
            End Set
        End Property

        Public Property Height11 As String
            Get
                Return _height11
            End Get
            Set(ByVal value As String)
                _height11 = value
                NotifyPropertyChanged("Height11")
            End Set
        End Property

        Public Property Height12 As String
            Get
                Return _height12
            End Get
            Set(ByVal value As String)
                _height12 = value
                NotifyPropertyChanged("Height12")
            End Set
        End Property


        Public Property Width7 As String
            Get
                Return _width7
            End Get
            Set(ByVal value As String)
                _width7 = value
                NotifyPropertyChanged("Width7")
            End Set
        End Property


        Public Property IsChecked1 As Boolean
            Get
                Return _ischecked1
            End Get
            Set(ByVal value As Boolean)
                _ischecked1 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 1)
                'FillListBoxList.DDCustomParameter = DDCustomParameter

                'If customTypeKeyOriginal = "2" Or customTypeKeyOriginal = "4" Or customTypeKeyOriginal = "6" Then
                '    DDCustomParameter = getCustomParameterCheckBox(value, 1)
                'End If
                NotifyPropertyChanged("IsChecked1")
            End Set
        End Property

        Public Property IsChecked2 As Boolean
            Get
                Return _ischecked2
            End Get
            Set(ByVal value As Boolean)
                _ischecked2 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 2)
                'FillListBoxList.DDCustomParameter = DDCustomParameter
                'If customTypeKeyOriginal = "2" Or customTypeKeyOriginal = "4" Then
                '    DDCustomParameter = getCustomParameterCheckBox(value, 2)
                'End If
                NotifyPropertyChanged("IsChecked2")
           End Set
        End Property

        Public Property IsChecked3 As Boolean
            Get
                Return _ischecked3
            End Get
            Set(ByVal value As Boolean)
                _ischecked3 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 3)
                'FillListBoxList.DDCustomParameter = DDCustomParameter
                'If customTypeKeyOriginal = "2" Or customTypeKeyOriginal = "4" Then
                '    DDCustomParameter = getCustomParameterCheckBox(value, 3)
                'End If
                NotifyPropertyChanged("IsChecked3")
            End Set
        End Property

        Public Property IsChecked4 As Boolean
            Get
                Return _ischecked4
            End Get
            Set(ByVal value As Boolean)
                _ischecked4 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 4)
                'FillListBoxList.DDCustomParameter = DDCustomParameter
                'If customTypeKeyOriginal = "2" Then
                '    DDCustomParameter = getCustomParameterCheckBox(value, 4)
                'End If
                NotifyPropertyChanged("IsChecked4")
            End Set
        End Property


        'YFC 20160111
        Public Property HeightSource1 As String
            Get
                Return _heightSource1
            End Get
            Set(ByVal value As String)
                _heightSource1 = value
                NotifyPropertyChanged("HeightSource1")
            End Set
        End Property

        Public Property VisibleSource1 As Visibility
            Get
                Return _visibleSource1
            End Get
            Set(ByVal value As Visibility)
                _visibleSource1 = value
                NotifyPropertyChanged("VisibleSource1")
            End Set
        End Property

        Public Property HeightSource2 As String
            Get
                Return _heightSource2
            End Get
            Set(ByVal value As String)
                _heightSource2 = value
                NotifyPropertyChanged("HeightSource2")
            End Set
        End Property

        Public Property VisibleSource2 As Visibility
            Get
                Return _visibleSource2
            End Get
            Set(ByVal value As Visibility)
                _visibleSource2 = value
                NotifyPropertyChanged("VisibleSource2")
            End Set
        End Property

        Public Property IsCheckedSource1 As Boolean
            Get
                Return _isCheckedSource1
            End Get
            Set(ByVal value As Boolean)
                _isCheckedSource1 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 11)
                NotifyPropertyChanged("IsCheckedSource1")
            End Set
        End Property

        Public Property IsCheckedSource2 As Boolean
            Get
                Return _isCheckedSource2
            End Get
            Set(ByVal value As Boolean)
                _isCheckedSource2 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 12)
                NotifyPropertyChanged("IsCheckedSource2")
            End Set
        End Property

        Public Property IsCheckedSource3 As Boolean
            Get
                Return _isCheckedSource3
            End Get
            Set(ByVal value As Boolean)
                _isCheckedSource3 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 13)
                NotifyPropertyChanged("IsCheckedSource3")
            End Set
        End Property

        Public Property IsCheckedSource4 As Boolean
            Get
                Return _isCheckedSource4
            End Get
            Set(ByVal value As Boolean)
                _isCheckedSource4 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 14)
                NotifyPropertyChanged("IsCheckedSource4")
            End Set
        End Property

        Public Property IsCheckedSource5 As Boolean
            Get
                Return _isCheckedSource5
            End Get
            Set(ByVal value As Boolean)
                _isCheckedSource5 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 15)
                NotifyPropertyChanged("IsCheckedSource5")
            End Set
        End Property

        Public Property IsCheckedSource6 As Boolean
            Get
                Return _isCheckedSource6
            End Get
            Set(ByVal value As Boolean)
                _isCheckedSource6 = value

                IsCheckedSource1 = _isCheckedSource6
                IsCheckedSource2 = _isCheckedSource6
                IsCheckedSource3 = _isCheckedSource6
                IsCheckedSource4 = _isCheckedSource6
                IsCheckedSource5 = _isCheckedSource6

                'DDCustomParameter = getCustomParameterCheckBox(value, 4)
                NotifyPropertyChanged("IsCheckedSource6")

                NotifyPropertyChanged("IsCheckedSource1")
                NotifyPropertyChanged("IsCheckedSource2")
                NotifyPropertyChanged("IsCheckedSource3")
                NotifyPropertyChanged("IsCheckedSource4")
                NotifyPropertyChanged("IsCheckedSource5")
            End Set
        End Property



        'YFC 20160111
        Public Property HeightMineralogy1 As String
            Get
                Return _heightMineralogy1
            End Get
            Set(ByVal value As String)
                _heightMineralogy1 = value
                NotifyPropertyChanged("HeightMineralogy1")
            End Set
        End Property

        Public Property VisibleMineralogy1 As Visibility
            Get
                Return _visibleMineralogy1
            End Get
            Set(ByVal value As Visibility)
                _visibleMineralogy1 = value
                NotifyPropertyChanged("VisibleMineralogy1")
            End Set
        End Property

        Public Property HeightMineralogy2 As String
            Get
                Return _heightMineralogy2
            End Get
            Set(ByVal value As String)
                _heightMineralogy2 = value
                NotifyPropertyChanged("HeightMineralogy2")
            End Set
        End Property

        Public Property VisibleMineralogy2 As Visibility
            Get
                Return _visibleMineralogy2
            End Get
            Set(ByVal value As Visibility)
                _visibleMineralogy2 = value
                NotifyPropertyChanged("VisibleMineralogy2")
            End Set
        End Property

        Public Property IsCheckedMineralogy1 As Boolean
            Get
                Return _isCheckedMineralogy1
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy1 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 21)
                NotifyPropertyChanged("IsCheckedMineralogy1")
            End Set
        End Property

        Public Property IsCheckedMineralogy2 As Boolean
            Get
                Return _isCheckedMineralogy2
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy2 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 22)
                NotifyPropertyChanged("IsCheckedMineralogy2")
            End Set
        End Property

        Public Property IsCheckedMineralogy3 As Boolean
            Get
                Return _isCheckedMineralogy3
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy3 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 23)
                NotifyPropertyChanged("IsCheckedMineralogy3")
            End Set
        End Property

        Public Property IsCheckedMineralogy4 As Boolean
            Get
                Return _isCheckedMineralogy4
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy4 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 24)
                NotifyPropertyChanged("IsCheckedMineralogy4")
            End Set
        End Property

        Public Property IsCheckedMineralogy5 As Boolean
            Get
                Return _isCheckedMineralogy5
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy5 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 25)
                NotifyPropertyChanged("IsCheckedMineralogy5")
            End Set
        End Property

        Public Property IsCheckedMineralogy6 As Boolean
            Get
                Return _isCheckedMineralogy6
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy6 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 26)
                NotifyPropertyChanged("IsCheckedMineralogy6")
            End Set
        End Property

        Public Property IsCheckedMineralogy7 As Boolean
            Get
                Return _isCheckedMineralogy7
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy7 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 27)
                NotifyPropertyChanged("IsCheckedMineralogy7")
            End Set
        End Property

        Public Property IsCheckedMineralogy8 As Boolean
            Get
                Return _isCheckedMineralogy8
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy8 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 28)
                NotifyPropertyChanged("IsCheckedMineralogy8")
            End Set
        End Property

        Public Property IsCheckedMineralogy9 As Boolean
            Get
                Return _isCheckedMineralogy9
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy9 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 29)
                NotifyPropertyChanged("IsCheckedMineralogy9")
            End Set
        End Property

        Public Property IsCheckedMineralogy10 As Boolean
            Get
                Return _isCheckedMineralogy10
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy10 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 30)
                NotifyPropertyChanged("IsCheckedMineralogy10")
            End Set
        End Property

        Public Property IsCheckedMineralogy11 As Boolean
            Get
                Return _isCheckedMineralogy11
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy11 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 31)
                NotifyPropertyChanged("IsCheckedMineralogy11")
            End Set
        End Property

        Public Property IsCheckedMineralogy12 As Boolean
            Get
                Return _isCheckedMineralogy12
            End Get
            Set(ByVal value As Boolean)
                _isCheckedMineralogy12 = value

                IsCheckedMineralogy1 = _isCheckedMineralogy12
                IsCheckedMineralogy2 = _isCheckedMineralogy12
                IsCheckedMineralogy3 = _isCheckedMineralogy12
                IsCheckedMineralogy4 = _isCheckedMineralogy12
                IsCheckedMineralogy5 = _isCheckedMineralogy12
                IsCheckedMineralogy6 = _isCheckedMineralogy12
                IsCheckedMineralogy7 = _isCheckedMineralogy12
                IsCheckedMineralogy8 = _isCheckedMineralogy12
                IsCheckedMineralogy9 = _isCheckedMineralogy12
                IsCheckedMineralogy10 = _isCheckedMineralogy12
                IsCheckedMineralogy11 = _isCheckedMineralogy12



                'DDCustomParameter = getCustomParameterCheckBox(value, 12)
                NotifyPropertyChanged("IsCheckedMineralogy12")

                NotifyPropertyChanged("IsCheckedMineralogy1")
                NotifyPropertyChanged("IsCheckedMineralogy2")
                NotifyPropertyChanged("IsCheckedMineralogy3")
                NotifyPropertyChanged("IsCheckedMineralogy4")
                NotifyPropertyChanged("IsCheckedMineralogy5")
                NotifyPropertyChanged("IsCheckedMineralogy6")
                NotifyPropertyChanged("IsCheckedMineralogy7")
                NotifyPropertyChanged("IsCheckedMineralogy8")
                NotifyPropertyChanged("IsCheckedMineralogy9")
                NotifyPropertyChanged("IsCheckedMineralogy10")
                NotifyPropertyChanged("IsCheckedMineralogy11")
            End Set
        End Property

        'YFC 20160111
        Public Property HeightOrganics1 As String
            Get
                Return _heightOrganics1
            End Get
            Set(ByVal value As String)
                _heightOrganics1 = value
                NotifyPropertyChanged("HeightOrganics1")
            End Set
        End Property

        Public Property VisibleOrganics1 As Visibility
            Get
                Return _visibleOrganics1
            End Get
            Set(ByVal value As Visibility)
                _visibleOrganics1 = value
                NotifyPropertyChanged("VisibleOrganics1")
            End Set
        End Property

        Public Property HeightOrganics2 As String
            Get
                Return _heightOrganics2
            End Get
            Set(ByVal value As String)
                _heightOrganics2 = value
                NotifyPropertyChanged("HeightOrganics2")
            End Set
        End Property

        Public Property VisibleOrganics2 As Visibility
            Get
                Return _visibleOrganics2
            End Get
            Set(ByVal value As Visibility)
                _visibleOrganics2 = value
                NotifyPropertyChanged("VisibleOrganics2")
            End Set
        End Property

        Public Property IsCheckedOrganics1 As Boolean
            Get
                Return _isCheckedOrganics1
            End Get
            Set(ByVal value As Boolean)
                _isCheckedOrganics1 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 41)
                NotifyPropertyChanged("IsCheckedOrganics1")
            End Set
        End Property

        Public Property IsCheckedOrganics2 As Boolean
            Get
                Return _isCheckedOrganics2
            End Get
            Set(ByVal value As Boolean)
                _isCheckedOrganics2 = value
                DDCustomParameter = getCustomParameterCheckBox(value, 42)
                NotifyPropertyChanged("IsCheckedOrganics2")
            End Set
        End Property

        Public Property IsCheckedOrganics3 As Boolean
            Get
                Return _isCheckedOrganics3
            End Get
            Set(ByVal value As Boolean)
                _isCheckedOrganics3 = value

                IsCheckedOrganics1 = _isCheckedOrganics3
                IsCheckedOrganics2 = _isCheckedOrganics3


                'DDCustomParameter = getCustomParameterCheckBox(value, 3)
                NotifyPropertyChanged("IsCheckedOrganics3")

                NotifyPropertyChanged("IsCheckedOrganics1")
                NotifyPropertyChanged("IsCheckedOrganics2")
            End Set
        End Property

        Private _DDParameterDataList_SelectedText As String
        Public Property DDParameterDataList_SelectedText() As String
            Get
                If DDParameterDataList Is Nothing Then Return String.Empty

                If (DDParameterDataList.Where(Function(d) d.IsSelected).Count() = 0) Then
                    Return "None"
                ElseIf (DDParameterDataList.Where(Function(d) d.IsSelected).Count() = 1) Then
                    Return DDParameterDataList.Where(Function(d) d.IsSelected).FirstOrDefault.DropdownParameterDataDescription.ToString()
                ElseIf (DDParameterDataList.Where(Function(d) d.IsSelected).Count() = DDParameterDataList.Count) Then
                    Return "All"
                Else
                    Return "Multi Selected"
                End If
            End Get
            Set(ByVal value As String)
                NotifyPropertyChanged("DDParameterDataList_SelectedText")
            End Set
        End Property


        Public Property DDParameterDataList As IList(Of DropdownDataParameterList)
            Get
                Return _ddParameterDataList
            End Get
            Set(ByVal value As IList(Of DropdownDataParameterList))
                _ddParameterDataList = value
                NotifyPropertyChanged("DDParameterDataList")
            End Set
        End Property

        'Public Property DDParameterDataKey As String
        '    Get
        '        Return _ddParameterDataKey
        '    End Get
        '    Set(ByVal value As String)
        '        _ddParameterDataKey = value
        '        DDCustomParameter = getCustomParameterText(value, 6)
        '        'FillListBoxList.DDCustomParameter = DDCustomParameter
        '        NotifyPropertyChanged("DDParameterDataKey")
        '    End Set
        'End Property

        Public Property DataHeight As String
            Get
                Return _dataHeight
            End Get
            Set(ByVal value As String)
                _dataHeight = value
                NotifyPropertyChanged("DataHeight")
            End Set
        End Property

        Public Property DataVisible As Visibility
            Get
                Return _dataVisible
            End Get
            Set(ByVal value As Visibility)
                _dataVisible = value
                NotifyPropertyChanged("DataVisible")
            End Set
        End Property

        Public Property DataLabelHeight As String
            Get
                Return _dataLabelHeight
            End Get
            Set(ByVal value As String)
                _dataLabelHeight = value
                NotifyPropertyChanged("DataLabelHeight")
            End Set
        End Property

        Public Property DataLabelVisible As Visibility
            Get
                Return _dataLabelVisible
            End Get
            Set(ByVal value As Visibility)
                _dataLabelVisible = value
                NotifyPropertyChanged("DataLabelVisible")
            End Set
        End Property


        'Public Property ListBoxKey1 As String
        '    Get
        '        Return _listBoxKey1
        '    End Get
        '    Set(ByVal value As String)
        '        _listBoxKey1 = value
        '        'NotifyPropertyChanged("ListBoxKey1")
        '    End Set
        'End Property


        'Public Property ListBoxCheckBox1 As Boolean
        '    Get
        '        Return _listBoxCheckBox1
        '    End Get
        '    Set(ByVal value As Boolean)
        '        _listBoxCheckBox1 = value

        '    End Set
        'End Property

        Private Function getUserSetKey(ByVal arrayKey As List(Of String)) As String
            'Dim a As String = IsChecked1.ToString

            
            Dim arlCustomParameterText As String() = Split(DDCustomParameter, Chr(13))
            Dim strParameterText As String = String.Empty

            If DDCustomParameter <> String.Empty Then
                If arrayKey IsNot Nothing Then
                    Dim strArrayKey As String = String.Empty
                    If arrayKey.Count > 0 Then
                        For intI As Integer = 0 To arrayKey.Count - 1
                            strArrayKey = strArrayKey + "" + arrayKey(intI).ToString + ";"
                        Next
                        strArrayKey = Mid(strArrayKey, 1, Len(strArrayKey) - 1)
                    End If

                    Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(1), "=")
                    arlCustomParameterText(1) = arlCustomParameterTextDetail(0) & "=" & strArrayKey
                Else
                    'Dim objWellObject As WellObject = New WellObject()
                    'Dim strUserId As String = objWellObject.getSurveysDefinitive(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.WellId, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)

                    Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(2), "=")
                    arlCustomParameterText(1) = arlCustomParameterTextDetail(0) & "="
                End If
            End If

            For intI As Integer = 0 To arlCustomParameterText.Count - 1
                strParameterText = strParameterText & arlCustomParameterText(intI) & Chr(13)
            Next

            strParameterText = Mid(strParameterText, 1, Len(strParameterText) - 1)



            Return strParameterText
        End Function

        


        'Public Property CheckedKey() As String
        '    Get
        '        Return _checkedKey
        '    End Get
        '    Set(ByVal value As String)
        '        _checkedKey = value
        '        NotifyPropertyChanged("CheckedKey")
        '    End Set
        'End Property


        'Public Property CheckedName() As String
        '    Get
        '        Return _checkedName
        '    End Get
        '    Set(ByVal value As String)
        '        _checkedName = value
        '        NotifyPropertyChanged("CheckedName")
        '    End Set
        'End Property


        'Public Property IsCheckedList() As Boolean
        '    Get
        '        Return _isCheckedList
        '    End Get
        '    Set(ByVal value As Boolean)
        '        _isCheckedList = value
        '        NotifyPropertyChanged("IsCheckedList")
        '    End Set
        'End Property


        Public Property DDCustomParameter As String
            Get
                Return _ddCustomParameter
            End Get
            Set(ByVal value As String)
                _ddCustomParameter = value
                NotifyPropertyChanged("DDCustomParameter")
            End Set
        End Property

        Private Sub getParameterFull()
            Dim selectedFirst As String = String.Empty

            Dim arlCustomParameterText As String() = Split(customParameterTextOriginal, "=")
            Select Case customTypeKeyOriginal
                Case "1"
                    VisibleControl(False, True, True, True, True, True, True, True, True, True, True, True, True, True, True)
                    Custom1 = getLabelDescription(arlCustomParameterText(0).Trim)
                    selectedFirst = String.Empty
                    DDParameterList1 = fillWellSketchUserSet(selectedFirst)
                    DDParameterKey1 = selectedFirst

                Case "2"
                    VisibleControl(True, True, True, True, False, True, False, False, False, True, True, True, True, True, True)

                    Custom5 = getLabelDescription(arlCustomParameterText(0).Trim)

                    Custom8 = getLabelDescription(arlCustomParameterText(1).Trim)

                    Custom9 = getLabelDescription(arlCustomParameterText(2).Trim)

                    Custom10 = getLabelDescription(arlCustomParameterText(3).Trim)
                Case "3"
                    VisibleControl(False, False, True, True, True, True, True, True, True, True, True, True, True, True, True)

                    Custom1 = getLabelDescription(arlCustomParameterText(0).Trim)
                    selectedFirst = String.Empty
                    DDParameterList1 = fillPlatform(selectedFirst)
                    DDParameterKey1 = selectedFirst

                    Custom2 = getLabelDescription(arlCustomParameterText(1).Trim)
                    selectedFirst = String.Empty
                    DDParameterList2 = fillPlatform2(selectedFirst)
                    DDParameterKey2 = selectedFirst

                Case "4"
                    '"GraphTypeName=" & Chr(13) & "GraphSurveyName=" & Chr(13) & "UserSetName=" & Chr(13) & "Formation=" & Chr(13) & "Point=" & Chr(13) & "LockAspect="

                    VisibleControl(True, False, True, True, False, False, False, False, True, True, True, True, True, True, True)

                    Custom6 = getLabelDescription(arlCustomParameterText(1).Trim)
                    ListBoxList1 = fillListBoxSurvey()
                    DDCustomParameter = getUserSetKey(FillListBoxList.ArrayKey)

                    'Custom1 = getLabelDescription(arlCustomParameterText(1).Trim)
                    'selectedFirst = String.Empty
                    'DDParameterList1 = fillSurvey2(selectedFirst)
                    'DDParameterKey1 = selectedFirst

                    Custom2 = getLabelDescription(arlCustomParameterText(0).Trim)
                    selectedFirst = String.Empty
                    DDParameterList2 = fillSurvey1(selectedFirst)
                    DDParameterKey2 = selectedFirst

                    Custom5 = getLabelDescription(arlCustomParameterText(3).Trim)

                    'Custom11 = getLabelDescription(arlCustomParameterText(2).Trim)
                    'selectedFirst = String.Empty
                    'DDParameterList5 = fillSurvey2(selectedFirst)
                    'DDParameterKey5 = selectedFirst

                    'Custom6 = getLabelDescription(arlCustomParameterText(2).Trim)
                    'ListBoxList1 = fillListBoxSurvey()

                    Custom8 = getLabelDescription(arlCustomParameterText(4).Trim)
                    IsChecked2 = True

                    Custom9 = getLabelDescription(arlCustomParameterText(5).Trim)
                    IsChecked3 = True
                Case "5"
                    VisibleControl(False, True, True, True, True, True, True, True, True, True, True, True, True, True, True)

                    Custom1 = "View"

                    selectedFirst = String.Empty
                    DDParameterList1 = fillPressure4(selectedFirst)
                    DDParameterKey1 = selectedFirst
                Case "6"
                    VisibleControl(False, False, False, False, False, True, True, True, True, True, True, True, True, True, True)

                    Custom1 = getLabelDescription(arlCustomParameterText(0).Trim)
                    selectedFirst = String.Empty
                    DDParameterList1 = fillHorner1(selectedFirst)
                    DDParameterKey1 = selectedFirst

                    Custom2 = getLabelDescription(arlCustomParameterText(1).Trim)
                    selectedFirst = String.Empty
                    DDParameterList2 = fillHorner2(selectedFirst)
                    DDParameterKey2 = selectedFirst

                    Custom3 = getLabelDescription(arlCustomParameterText(2).Trim)
                    selectedFirst = String.Empty
                    DDParameterList3 = fillHorner3(selectedFirst)
                    DDParameterKey3 = selectedFirst

                    Custom4 = getLabelDescription(arlCustomParameterText(3).Trim)
                    selectedFirst = String.Empty
                    DDParameterList4 = fillHorner4(selectedFirst)
                    DDParameterKey4 = selectedFirst

                    Custom5 = getLabelDescription(arlCustomParameterText(4).Trim)

                    Custom11 = getLabelDescription(arlCustomParameterText(5).Trim)
                    selectedFirst = String.Empty
                    DDParameterList5 = fillHorner5(selectedFirst)
                    DDParameterKey5 = selectedFirst

                Case "7"
                    VisibleControl(True, True, True, True, True, True, True, True, True, True, False, False, True, False, False)
                    selectedFirst = String.Empty
                    DDParameterDataList = fillDataDepth(selectedFirst)
                    DDParameterDataList_SelectedText = "All"
                    'DDParameterDataKey = selectedFirst

                    IsCheckedSource6 = True
                    IsCheckedMineralogy12 = True

                Case "8"
                    VisibleControl(True, True, True, True, True, True, True, True, True, True, False, True, False, False, False)
                    DDParameterDataList = fillDataDepth(selectedFirst)
                    DDParameterDataList_SelectedText = "All"
                    'DDParameterDataKey = selectedFirst

                    IsCheckedSource6 = True
                    IsCheckedOrganics3 = True

                Case "9"
                    VisibleControl(False, True, True, True, True, True, True, True, True, True, True, True, True, True, True)

                    Custom1 = "Mineralogy View"

                    selectedFirst = String.Empty
                    DDParameterList1 = fillMineralogyPlot8(selectedFirst)
                    DDParameterKey1 = selectedFirst

                Case "10"
                    VisibleControl(False, True, True, True, True, True, True, True, True, True, True, True, True, True, True)

                    Custom1 = "Organics View"

                    selectedFirst = String.Empty
                    DDParameterList1 = fillOrganicsPlot9(selectedFirst)
                    DDParameterKey1 = selectedFirst

                Case "11"
                    VisibleControl(False, True, True, True, True, True, True, True, True, True, True, True, True, True, True)

                    Custom1 = "TDC View"

                    selectedFirst = String.Empty
                    DDParameterList1 = fillTDCView(selectedFirst)
                    DDParameterKey1 = selectedFirst

                Case "12"
                    VisibleControl(False, True, True, True, True, True, True, True, True, True, True, True, True, True, True)
                    Custom1 = "LWD Run"

                    selectedFirst = String.Empty
                    DDParameterList1 = fillLWDChart(selectedFirst)
                    DDParameterKey1 = selectedFirst

                Case "13"
                    VisibleControl(False, True, True, True, True, True, True, True, True, True, True, True, True, True, True)
                    Custom1 = "Wireline Pressure"

                    selectedFirst = String.Empty
                    DDParameterList1 = fillWirelinePressureChart(selectedFirst)
                    DDParameterKey1 = selectedFirst

                Case "14"
                    VisibleControl(False, True, True, True, True, True, True, True, True, True, True, True, True, True, True)
                    Custom1 = "Wireline Logging"

                    selectedFirst = String.Empty
                    DDParameterList1 = fillWirelineLoggingChart(selectedFirst)
                    DDParameterKey1 = selectedFirst

                    'Add YFC 20230905 === Add Company Logo =========================
                Case "15"
                    VisibleControl(True, True, True, True, True, True, True, True, True, True, True, True, True, True, True)

                Case "16"
                    VisibleControl(True, True, True, True, True, True, True, True, True, True, True, True, True, True, True)
                    'Add YFC 20230905 === Add Company Logo =========================
            End Select
        End Sub

        Private Function getCustomParameterTextDesc(ByVal parameterKey As String, ByVal ddKey As Integer) As String
            Dim parameterDesc As String = String.Empty

            Select Case ddKey
                Case 1
                    For intK As Integer = 0 To DDParameterList1.Count - 1
                        If DDParameterList1.Item(intK).DropdownParameterKey1 = parameterKey Then
                            'parameterDesc = DDParameterList1.Item(intK).DropdownParameterDescription1
                            If customTypeKeyOriginal = "1" Or customTypeKeyOriginal = "5" Or customTypeKeyOriginal = "6" Or customTypeKeyOriginal = "9" Or customTypeKeyOriginal = "10" Or customTypeKeyOriginal = "11" Or customTypeKeyOriginal = "12" Or customTypeKeyOriginal = "13" Or customTypeKeyOriginal = "14" Then
                                parameterDesc = DDParameterList1.Item(intK).DropdownParameterKey1
                            Else
                                parameterDesc = DDParameterList1.Item(intK).DropdownParameterDescription1
                            End If
                            Exit For
                        End If
                    Next
                Case 2
                    For intK As Integer = 0 To DDParameterList2.Count - 1
                        If DDParameterList2.Item(intK).DropdownParameterKey2 = parameterKey Then
                            If customTypeKeyOriginal = "3" Then
                                parameterDesc = DDParameterList2.Item(intK).DropdownParameterKey2
                            Else
                                parameterDesc = DDParameterList2.Item(intK).DropdownParameterDescription2
                            End If
                            'parameterDesc = DDParameterList2.Item(intK).DropdownParameterDescription2
                            Exit For
                        End If
                    Next
                Case 3
                    For intK As Integer = 0 To DDParameterList3.Count - 1
                        If DDParameterList3.Item(intK).DropdownParameterKey3 = parameterKey Then
                            'If customTypeKeyOriginal = "5" Then
                            '    parameterDesc = DDParameterList3.Item(intK).DropdownParameterKey3
                            'Else
                            '    parameterDesc = DDParameterList3.Item(intK).DropdownParameterDescription3
                            'End If
                            parameterDesc = DDParameterList3.Item(intK).DropdownParameterDescription3
                            Exit For
                        End If
                    Next
                Case 4
                    For intK As Integer = 0 To DDParameterList4.Count - 1
                        If DDParameterList4.Item(intK).DropdownParameterKey4 = parameterKey Then
                            parameterDesc = DDParameterList4.Item(intK).DropdownParameterDescription4
                            Exit For
                        End If
                    Next

                Case 5
                    For intK As Integer = 0 To DDParameterList5.Count - 1
                        If DDParameterList5.Item(intK).DropdownParameterKey5 = parameterKey Then
                            If customTypeKeyOriginal = "6" Then
                                parameterDesc = DDParameterList5.Item(intK).DropdownParameterDescription5
                            Else
                                parameterDesc = DDParameterList5.Item(intK).DropdownParameterKey5
                            End If
                            Exit For
                        End If
                    Next
                Case 6
                    For intK As Integer = 0 To DDParameterDataList.Count - 1
                        If DDParameterDataList.Item(intK).DropdownParameterDataKey = parameterKey Then
                            parameterDesc = DDParameterDataList.Item(intK).DropdownParameterDataKey
                            Exit For
                        End If
                    Next
                    'Case 6
                    '    For intK As Integer = 0 To DDParameterList6.Count - 1
                    '        If DDParameterList6.Item(intK).DropdownParameterKey6 = parameterKey Then
                    '            parameterDesc = DDParameterList6.Item(intK).DropdownParameterDescription6
                    '            Exit For
                    '        End If
                    '    Next
            End Select

            Return parameterDesc
        End Function

        Public Function getCustomParameterCheckBox(ByVal value As Boolean, ByVal chkKey As Integer) As String
            If chkKey = 1 And customTypeKeyOriginal = "4" Then
                'FillListBoxList.ArrayKey = New List(Of String)
                'DDCustomParameter = getUserSetKey(Nothing)

                'Dim arlCustomText As String() = Split(customParameterTextOriginal, "=")
                'Custom6 = getLabelDescription(arlCustomText(2).Trim)
                'ListBoxList1 = fillListBoxSurvey()

                Dim arlCustomText As String() = Split(customParameterTextOriginal, "=")
                Dim selectedFirst As String = String.Empty
                Custom11 = getLabelDescription(arlCustomText(2).Trim)
                selectedFirst = String.Empty
                DDParameterList5 = fillSurvey2(selectedFirst)
                DDParameterKey5 = selectedFirst
                DDCustomParameter = getCustomParameterText(DDParameterKey5, 5, value)
            End If

            If chkKey = 1 And customTypeKeyOriginal = "6" Then
                If value Then
                    VisibleControl(False)
                Else
                    VisibleControl(True)
                End If
            End If

            Dim arlCustomParameterText As String() = Split(DDCustomParameter, Chr(13))
            Dim strParameterText As String = String.Empty

            If DDCustomParameter <> String.Empty Then
                Select Case chkKey
                    Case 1
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(0), "=")
                        If customTypeKeyOriginal = "2" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(0), "=")

                            If value Then

                                arlCustomParameterText(0) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(0) = arlCustomParameterTextDetail(0) & "=False"
                            End If

                        ElseIf customTypeKeyOriginal = "4" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(3), "=")

                            If value Then
                                VisibleControl(False)
                                arlCustomParameterText(3) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                VisibleControl(True)
                                arlCustomParameterText(3) = arlCustomParameterTextDetail(0) & "=False"
                            End If

                        ElseIf customTypeKeyOriginal = "6" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(4), "=")

                            If value Then
                                arlCustomParameterText(4) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(4) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If

                    Case 2
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "4" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(4), "=")

                            If value Then
                                arlCustomParameterText(4) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(4) = arlCustomParameterTextDetail(0) & "=False"
                            End If

                        ElseIf customTypeKeyOriginal = "2" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(1), "=")

                            If value Then
                                arlCustomParameterText(1) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(1) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If

                    Case 3
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "4" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(5), "=")

                            If value Then
                                arlCustomParameterText(5) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(5) = arlCustomParameterTextDetail(0) & "=False"
                            End If

                        ElseIf customTypeKeyOriginal = "2" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(2), "=")

                            If value Then
                                arlCustomParameterText(2) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(2) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If

                    Case 4
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "2" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(3), "=")

                            If value Then
                                arlCustomParameterText(3) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(3) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If

                    Case 11
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Or customTypeKeyOriginal = "8" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(0), "=")

                            If value Then
                                arlCustomParameterText(0) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(0) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 12
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Or customTypeKeyOriginal = "8" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(1), "=")

                            If value Then
                                arlCustomParameterText(1) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(1) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 13
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Or customTypeKeyOriginal = "8" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(2), "=")

                            If value Then
                                arlCustomParameterText(2) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(2) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 14
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Or customTypeKeyOriginal = "8" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(3), "=")

                            If value Then
                                arlCustomParameterText(3) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(3) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 15
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Or customTypeKeyOriginal = "8" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(4), "=")

                            If value Then
                                arlCustomParameterText(4) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(4) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If



                    Case 21
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(5), "=")

                            If value Then
                                arlCustomParameterText(5) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(5) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 22
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(6), "=")

                            If value Then
                                arlCustomParameterText(6) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(6) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 23
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(7), "=")

                            If value Then
                                arlCustomParameterText(7) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(7) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 24
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(8), "=")

                            If value Then
                                arlCustomParameterText(8) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(8) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 25
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(9), "=")

                            If value Then
                                arlCustomParameterText(9) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(9) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 26
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(10), "=")

                            If value Then
                                arlCustomParameterText(10) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(10) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 27
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(11), "=")

                            If value Then
                                arlCustomParameterText(11) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(11) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 28
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(12), "=")

                            If value Then
                                arlCustomParameterText(12) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(12) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 29
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(13), "=")

                            If value Then
                                arlCustomParameterText(13) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(13) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 30
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(14), "=")

                            If value Then
                                arlCustomParameterText(14) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(14) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 31
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "7" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(15), "=")

                            If value Then
                                arlCustomParameterText(15) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(15) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If

                    Case 41
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "8" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(5), "=")

                            If value Then
                                arlCustomParameterText(5) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(5) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                    Case 42
                        Dim arlCustomParameterTextDetail As String() '= Split(arlCustomParameterText(1), "=")
                        If customTypeKeyOriginal = "8" Then
                            arlCustomParameterTextDetail = Split(arlCustomParameterText(6), "=")

                            If value Then
                                arlCustomParameterText(6) = arlCustomParameterTextDetail(0) & "=True"
                            Else
                                arlCustomParameterText(6) = arlCustomParameterTextDetail(0) & "=False"
                            End If
                        End If
                End Select

                For intI As Integer = 0 To arlCustomParameterText.Count - 1
                    strParameterText = strParameterText & arlCustomParameterText(intI) & Chr(13)
                Next

                strParameterText = Mid(strParameterText, 1, Len(strParameterText) - 1)
            End If

            
            Return strParameterText
        End Function


        Private Function getCustomParameterText(ByVal value As String, ByVal ddKey As Integer, Optional ByVal valueFormation As Boolean = False) As String
            'Dim a As String = IsChecked1.ToString

            Dim arlCustomParameterText As String() = Split(DDCustomParameter, Chr(13))
            Dim strParameterText As String = String.Empty

            If DDCustomParameter <> String.Empty Then
                Select Case ddKey
                    Case 1
                        If customTypeKeyOriginal = "1" Or customTypeKeyOriginal = "3" Or customTypeKeyOriginal = "6" Or customTypeKeyOriginal = "9" Or customTypeKeyOriginal = "10" Or customTypeKeyOriginal = "11" Or customTypeKeyOriginal = "12" Or customTypeKeyOriginal = "13" Or customTypeKeyOriginal = "14" Then
                            Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(0), "=")
                            arlCustomParameterText(0) = arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey)
                            'ElseIf customTypeKeyOriginal = "4" Then
                            '    Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(1), "=")
                            '    arlCustomParameterText(1) = arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey)
                        ElseIf customTypeKeyOriginal = "5" Then
                            Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(2), "=")
                            strParameterText = fillPressure5(value) & arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey) & Chr(13)
                        End If
                    Case 2
                        If customTypeKeyOriginal = "3" Or customTypeKeyOriginal = "6" Then
                            Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(1), "=")
                            arlCustomParameterText(1) = arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey)
                        ElseIf customTypeKeyOriginal = "4" Then
                            Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(0), "=")
                            arlCustomParameterText(0) = arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey)
                        End If

                    Case 3
                        If customTypeKeyOriginal = "6" Then
                            Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(2), "=")
                            arlCustomParameterText(2) = arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey)
                        End If

                    Case 4
                        If customTypeKeyOriginal = "6" Then
                            Dim selectedFirst As String = String.Empty
                            Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(3), "=")
                            arlCustomParameterText(3) = arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey)

                            selectedFirst = String.Empty
                            DDParameterList5 = fillHorner5(selectedFirst, value)
                            DDParameterKey5 = selectedFirst


                        End If
                    Case 5
                        If customTypeKeyOriginal = "4" Then
                            Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(2), "=")
                            If valueFormation Then
                                arlCustomParameterText(2) = arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey)
                            Else
                                arlCustomParameterText(2) = arlCustomParameterTextDetail(0) & "="
                            End If
                        ElseIf customTypeKeyOriginal = "6" Then
                            Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(5), "=")
                            If valueFormation Then
                                arlCustomParameterText(5) = arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey)
                            Else
                                arlCustomParameterText(5) = arlCustomParameterTextDetail(0) & "="
                            End If
                        End If

                    Case 6
                        If customTypeKeyOriginal = "7" Then
                            Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(16), "=")
                            arlCustomParameterText(16) = arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey)
                        ElseIf customTypeKeyOriginal = "8" Then
                            Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(7), "=")
                            arlCustomParameterText(7) = arlCustomParameterTextDetail(0) & "=" & getCustomParameterTextDesc(value, ddKey)
                        End If
                End Select

                If customTypeKeyOriginal <> "5" Then
                    For intI As Integer = 0 To arlCustomParameterText.Count - 1
                        strParameterText = strParameterText & arlCustomParameterText(intI) & Chr(13)
                    Next
                End If


                strParameterText = Mid(strParameterText, 1, Len(strParameterText) - 1)
            End If

            Return strParameterText
        End Function

        Public Sub VisibleControl(ByVal blnHide11 As Boolean)
            If blnHide11 Then
                Visible11 = Visibility.Hidden
                Height11 = "0"
            Else
                Visible11 = Visibility.Visible
                Height11 = "Auto"
            End If
        End Sub

        'Update YFC 20160113 Add For Source, Mineralogy and Organics
        Public Sub VisibleControl(ByVal blnHide1 As Boolean, ByVal blnHide2 As Boolean, ByVal blnHide3 As Boolean, ByVal blnHide4 As Boolean, ByVal blnHide5 As Boolean _
                                  , ByVal blnHide6 As Boolean, ByVal blnHide8 As Boolean, ByVal blnHide9 As Boolean, ByVal blnHide10 As Boolean, ByVal blnHide11 As Boolean _
                                  , ByVal blnHide12 As Boolean, ByVal blnHide13 As Boolean, ByVal blnHide14 As Boolean, ByVal blnHide15 As Boolean, ByVal blnHide16 As Boolean)

            If blnHide6 Then
                Visible6 = Visibility.Hidden
                Height6 = "0"
                Height7 = "0"
                Width7 = "0"
            Else
                Visible6 = Visibility.Visible
                Height6 = "Auto"
                Height7 = "70"
                Width7 = "Auto"
            End If

            If blnHide1 Then
                Visible1 = Visibility.Hidden
                Height1 = "0"
            Else
                Visible1 = Visibility.Visible
                Height1 = "Auto"
            End If

            If blnHide2 Then
                Visible2 = Visibility.Hidden
                Height2 = "0"
            Else
                Visible2 = Visibility.Visible
                Height2 = "Auto"
            End If

            If blnHide3 Then
                Visible3 = Visibility.Hidden
                Height3 = "0"
            Else
                Visible3 = Visibility.Visible
                Height3 = "Auto"
            End If

            If blnHide4 Then
                Visible4 = Visibility.Hidden
                Height4 = "0"
            Else
                Visible4 = Visibility.Visible
                Height4 = "Auto"
            End If


            If blnHide5 Then
                Visible5 = Visibility.Hidden
                Height5 = "0"
                IsChecked1 = Not blnHide5
            Else
                Visible5 = Visibility.Visible
                Height5 = "Auto"
                IsChecked2 = blnHide5
            End If

            If blnHide11 Then
                Visible11 = Visibility.Hidden
                Height11 = "0"
            Else
                Visible11 = Visibility.Visible
                Height11 = "Auto"
            End If



            If blnHide8 Then
                Visible8 = Visibility.Hidden
                Height8 = "0"
                IsChecked2 = Not blnHide8
            Else
                Visible8 = Visibility.Visible
                Height8 = "Auto"
                IsChecked2 = blnHide8
            End If

            If blnHide9 Then
                Visible9 = Visibility.Hidden
                Height9 = "0"
                IsChecked3 = Not blnHide9
            Else
                Visible9 = Visibility.Visible
                Height9 = "Auto"
                IsChecked3 = blnHide9
            End If

            If blnHide10 Then
                Visible10 = Visibility.Hidden
                Height10 = "0"
                IsChecked4 = Not blnHide10
            Else
                Visible10 = Visibility.Visible
                Height10 = "Auto"
                IsChecked4 = blnHide10
            End If

            'For Source
            If blnHide12 Then
                VisibleSource1 = Visibility.Hidden
                HeightSource1 = "0"
                VisibleSource2 = Visibility.Hidden
                HeightSource2 = "0"
                IsCheckedSource6 = Not blnHide12
            Else
                VisibleSource1 = Visibility.Visible
                HeightSource1 = "Auto"
                VisibleSource2 = Visibility.Visible
                HeightSource2 = "Auto"
                IsCheckedSource6 = blnHide12
            End If

            'For Mineralogy
            If blnHide13 Then
                VisibleMineralogy1 = Visibility.Hidden
                HeightMineralogy1 = "0"
                VisibleMineralogy2 = Visibility.Hidden
                HeightMineralogy2 = "0"
                IsCheckedMineralogy12 = Not blnHide13
            Else
                VisibleMineralogy1 = Visibility.Visible
                HeightMineralogy1 = "Auto"
                VisibleMineralogy2 = Visibility.Visible
                HeightMineralogy2 = "Auto"
                IsCheckedMineralogy12 = blnHide13
            End If

            'For Organics
            If blnHide14 Then
                VisibleOrganics1 = Visibility.Hidden
                HeightOrganics1 = "0"
                VisibleOrganics2 = Visibility.Hidden
                HeightOrganics2 = "0"
                IsCheckedOrganics3 = Not blnHide14
            Else
                VisibleOrganics1 = Visibility.Visible
                HeightOrganics1 = "Auto"
                VisibleOrganics2 = Visibility.Visible
                HeightOrganics2 = "Auto"
                IsCheckedOrganics3 = blnHide14
            End If

            'Data Depth
            If blnHide15 Then
                DataLabelVisible = Visibility.Hidden
                DataLabelHeight = "0"
            Else
                DataLabelVisible = Visibility.Visible
                DataLabelHeight = "Auto"
            End If

            If blnHide16 Then
                DataVisible = Visibility.Hidden
                DataHeight = "0"
            Else
                DataVisible = Visibility.Visible
                DataHeight = "Auto"
            End If
        End Sub

        Public Sub New(ByVal dropdownCustomParameter As String, Optional ByVal objectKey As String = Nothing)
            DDCustomParameter = dropdownCustomParameter
            customParameterTextOriginal = dropdownCustomParameter
            customTypeKeyOriginal = objectKey

            'ArrayKey = New List(Of String)

            FillListBoxList.ArrayKey = New List(Of String)


            VisibleControl(False, True, True, True, True, True, True, True, True, True, True, True, True, True, True)

            If objectKey IsNot Nothing Then
                getParameterFull()
            End If

            'FillListBoxList.DDCustomParameter = DDCustomParameter

        End Sub

        Private Function fillWellSketchUserSet(ByRef _selectedFirst As String) As List(Of DropdownParameterList1)
            Dim pdparameterList1 As New List(Of DropdownParameterList1)
            Dim objWellObject As WellObject = New WellObject()
            'Dim dt As DataTable = objWellObject.getSurveys(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.WellId, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)
            Dim dt As DataTable = objWellObject.getUserSet(ucBaseEditor.MainWindow.Repository.dbConnectionString)

            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    pdparameterList1.Add(New DropdownParameterList1(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))
                    If intI = 0 Then
                        _selectedFirst = CStr(intI + 1)
                    End If
                Next
            End If

            Return pdparameterList1
        End Function

        

        Private Function fillLWDChart(ByRef _selectedFirst As String) As List(Of DropdownParameterList1)
            Dim pdparameterList1 As New List(Of DropdownParameterList1)
            Dim objWellObject As WellObject = New WellObject()
            Dim dt As DataTable = objWellObject.getParameterLWDChart(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)

            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    pdparameterList1.Add(New DropdownParameterList1(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))
                    If intI = 0 Then
                        _selectedFirst = dt.Rows(0)(0).ToString ' CStr(intI + 1)
                    End If
                Next
            End If

            Return pdparameterList1
        End Function

        

        Private Function fillWirelinePressureChart(ByRef _selectedFirst As String) As List(Of DropdownParameterList1)
            Dim pdparameterList1 As New List(Of DropdownParameterList1)
            Dim objWellObject As WellObject = New WellObject()
            Dim dt As DataTable = objWellObject.getParameterWirelinePressureChart(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)

            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    pdparameterList1.Add(New DropdownParameterList1(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))
                    If intI = 0 Then
                        _selectedFirst = dt.Rows(0)(0).ToString ' CStr(intI + 1)
                    End If
                Next
            End If

            Return pdparameterList1
        End Function

        Private Function fillWirelineLoggingChart(ByRef _selectedFirst As String) As List(Of DropdownParameterList1)
            Dim pdparameterList1 As New List(Of DropdownParameterList1)
            Dim objWellObject As WellObject = New WellObject()
            Dim dt As DataTable = objWellObject.getParameterWirelineLoggingChart(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)

            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    pdparameterList1.Add(New DropdownParameterList1(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))
                    If intI = 0 Then
                        _selectedFirst = dt.Rows(0)(0).ToString ' CStr(intI + 1)
                    End If
                Next
            End If

            Return pdparameterList1
        End Function

        Private Function fillPlatform(ByRef _selectedFirst As String) As List(Of DropdownParameterList1)
            Dim pdparameterlist1 As New List(Of DropdownParameterList1)

            pdparameterlist1.Add(New DropdownParameterList1("1", "Slot Layout"))
            pdparameterlist1.Add(New DropdownParameterList1("2", "Spider Plot"))

            _selectedFirst = "1"

            Return pdparameterlist1
        End Function

        Private Function fillPlatform2(ByRef _selectedFirst As String) As List(Of DropdownParameterList2)
            Dim pdparameterList2 As New List(Of DropdownParameterList2)
            Dim objWellObject As WellObject = New WellObject()
            'Dim dt As DataTable = objWellObject.getSurveys(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.WellId, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)
            Dim dt As DataTable = objWellObject.getPlatform(ucBaseEditor.MainWindow.Repository.dbConnectionString)

            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    pdparameterList2.Add(New DropdownParameterList2(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))
                    If intI = 0 Then
                        _selectedFirst = dt.Rows(intI)(0).ToString
                    End If
                Next
            End If

            Return pdparameterList2
        End Function

        'Private Function fillSixAMTrueOrFalse1() As List(Of DropdownParameterList1)
        '    Dim pdparameterlist1 As New List(Of DropdownParameterList1)

        '    pdparameterlist1.Add(New DropdownParameterList1("1", "True"))
        '    pdparameterlist1.Add(New DropdownParameterList1("2", "False"))

        '    Return pdparameterlist1
        'End Function

        'Private Function fillSixAMTrueOrFalse2() As List(Of DropdownParameterList2)
        '    Dim pdparameterlist2 As New List(Of DropdownParameterList2)

        '    pdparameterlist2.Add(New DropdownParameterList2("1", "True"))
        '    pdparameterlist2.Add(New DropdownParameterList2("2", "False"))

        '    Return pdparameterlist2
        'End Function

        'Private Function fillSixAMTrueOrFalse3() As List(Of DropdownParameterList3)
        '    Dim pdparameterlist3 As New List(Of DropdownParameterList3)

        '    pdparameterlist3.Add(New DropdownParameterList3("1", "True"))
        '    pdparameterlist3.Add(New DropdownParameterList3("2", "False"))

        '    Return pdparameterlist3
        'End Function

        'Private Function fillSixAMTrueOrFalse4() As List(Of DropdownParameterList4)
        '    Dim pdparameterlist4 As New List(Of DropdownParameterList4)

        '    pdparameterlist4.Add(New DropdownParameterList4("1", "True"))
        '    pdparameterlist4.Add(New DropdownParameterList4("2", "False"))

        '    Return pdparameterlist4
        'End Function

        Private Function fillSurvey1(ByRef _selectedFirst As String) As List(Of DropdownParameterList2)
            Dim pdparameterList2 As New List(Of DropdownParameterList2)

            pdparameterList2.Add(New DropdownParameterList2("1", "True Vertical Depth"))
            pdparameterList2.Add(New DropdownParameterList2("2", "X/Y Displacement"))
            pdparameterList2.Add(New DropdownParameterList2("3", "Easting/Northing Displacement"))
            pdparameterList2.Add(New DropdownParameterList2("4", "True Vertical Depth vs Dogleg Severity"))
            pdparameterList2.Add(New DropdownParameterList2("5", "True Vertical Depth vs Inclination"))
            pdparameterList2.Add(New DropdownParameterList2("6", "True Vertical Depth vs Azimuth"))
            pdparameterList2.Add(New DropdownParameterList2("7", "Measured Depth vs Dogleg Severity"))
            pdparameterList2.Add(New DropdownParameterList2("8", "Measured Depth vs Inclination"))
            pdparameterList2.Add(New DropdownParameterList2("9", "Measured Depth vs Azimuth"))

            _selectedFirst = "1"

            Return pdparameterList2
        End Function

        Private Function fillSurvey2(ByRef _selectedFirst As String) As List(Of DropdownParameterList5)
            Dim pdparameterList5 As New List(Of DropdownParameterList5)
            Dim objWellObject As WellObject = New WellObject()
            'Dim dt As DataTable = objWellObject.getSurveys(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.WellId, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)
            Dim dt As DataTable = objWellObject.getUserSet(ucBaseEditor.MainWindow.Repository.dbConnectionString)

            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    pdparameterList5.Add(New DropdownParameterList5(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))
                    If intI = 0 Then
                        _selectedFirst = CStr(intI + 1)
                    End If
                Next
            End If

            Return pdparameterList5
        End Function

        'Private Function fillSurvey1() As List(Of DropdownParameterList1)
        '    Dim pdparameterlist1 As New List(Of DropdownParameterList1)

        '    pdparameterlist1.Add(New DropdownParameterList1("1", "True Vertical Depth"))
        '    pdparameterlist1.Add(New DropdownParameterList1("2", "X/Y Displacement"))
        '    pdparameterlist1.Add(New DropdownParameterList1("3", "Easting/Northing Displacement"))
        '    pdparameterlist1.Add(New DropdownParameterList1("4", "True Vertical Depth vs Dogleg Severity"))
        '    pdparameterlist1.Add(New DropdownParameterList1("5", "True Vertical Depth vs Inclination"))
        '    pdparameterlist1.Add(New DropdownParameterList1("6", "True Vertical Depth vs Azimuth"))
        '    pdparameterlist1.Add(New DropdownParameterList1("7", "Measured Depth vs Dogleg Severity"))
        '    pdparameterlist1.Add(New DropdownParameterList1("8", "Measured Depth vs Inclination"))
        '    pdparameterlist1.Add(New DropdownParameterList1("9", "Measured Depth vs Azimuth"))

        '    Return pdparameterlist1
        'End Function

        'Private Function fillSurvey2() As List(Of DropdownParameterList2)
        '    Dim pdparameterlist2 As New List(Of DropdownParameterList2)
        '    Dim objWellObject As WellObject = New WellObject()
        '    Dim dt As DataTable = objWellObject.getSurveys(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.WellId, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)

        '    If dt.Rows.Count > 0 Then
        '        For intI As Integer = 0 To dt.Rows.Count - 1
        '            pdparameterlist2.Add(New DropdownParameterList2(CStr(intI + 1), dt.Rows(intI)(0).ToString))
        '        Next
        '    End If

        '    Return pdparameterlist2
        'End Function

        'Private Function fillSurvey3() As List(Of DropdownParameterList3)
        '    Dim pdparameterlist3 As New List(Of DropdownParameterList3)
        '    Dim objWellObject As WellObject = New WellObject()
        '    Dim dt As DataTable = objWellObject.getUserSet(ucBaseEditor.MainWindow.Repository.dbConnectionString)

        '    If dt.Rows.Count > 0 Then
        '        For intI As Integer = 0 To dt.Rows.Count - 1
        '            pdparameterlist3.Add(New DropdownParameterList3(CStr(intI + 1), dt.Rows(intI)(0).ToString))
        '        Next
        '    End If

        '    Return pdparameterlist3
        'End Function

        '"GraphTypeName=" & Chr(13) & "GraphSurveyName=" & Chr(13) & "UserSetName=" & Chr(13) & "Formation=" & Chr(13) & "Point=" & Chr(13) & "LockAspect="
        Private Function fillListBoxSurvey() As List(Of FillListBoxList)
            Dim pListBoxList As New List(Of FillListBoxList)
            Dim objWellObject As WellObject = New WellObject()
            'Dim dt As DataTable = objWellObject.getUserSet(ucBaseEditor.MainWindow.Repository.dbConnectionString)
            Dim dt As DataTable = objWellObject.getSurveys(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.WellId, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)
            
            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    'pListBoxList.Add(New FillListBoxList(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString, False))
                    _eventListBoxList1 = New FillListBoxList(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString, CBool(dt.Rows(intI)(2)))
                    AddHandler _eventListBoxList1.PropertyChanged, AddressOf _eventListBoxList1_PropertyChanged
                    pListBoxList.Add(_eventListBoxList1)

                    If CBool(dt.Rows(intI)(2)) Then
                        FillListBoxList.ArrayKey.Add(dt.Rows(intI)(0).ToString)
                    End If
                Next
            End If

            Return pListBoxList
        End Function

        'Private Function fillSurveyTrueOrFalse4() As List(Of DropdownParameterList4)
        '    Dim pdparameterlist4 As New List(Of DropdownParameterList4)

        '    pdparameterlist4.Add(New DropdownParameterList4("1", "True"))
        '    pdparameterlist4.Add(New DropdownParameterList4("2", "False"))


        '    Return pdparameterlist4
        'End Function

        'Private Function fillSurveyTrueOrFalse5() As List(Of DropdownParameterList5)
        '    Dim pdparameterlist5 As New List(Of DropdownParameterList5)

        '    pdparameterlist5.Add(New DropdownParameterList5("1", "True"))
        '    pdparameterlist5.Add(New DropdownParameterList5("2", "False"))


        '    Return pdparameterlist5
        'End Function

        'Private Function fillSurveyTrueOrFalse6() As List(Of DropdownParameterList6)
        '    Dim pdparameterlist6 As New List(Of DropdownParameterList6)

        '    pdparameterlist6.Add(New DropdownParameterList6("1", "True"))
        '    pdparameterlist6.Add(New DropdownParameterList6("2", "False"))


        '    Return pdparameterlist6
        'End Function

        Private Function fillHorner1(ByRef _selectedFirst As String) As List(Of DropdownParameterList1)
            Dim pdparameterlist1 As New List(Of DropdownParameterList1)

            Dim objWellObject As WellObject = New WellObject()
            Dim dt As DataTable = objWellObject.getSuiteAndMudDate(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)
            Dim strDateFormat As String = String.Empty
            Dim strWMAuto As String = String.Empty
            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    If Not IsDBNull(dt.Rows(intI)(3)) Then
                        strDateFormat = Format(CDate(dt.Rows(intI)(3).ToString), "dd/MM/yyyy")
                    End If

                    If Not IsDBNull(dt.Rows(intI)(1)) Then
                        strWMAuto = dt.Rows(intI)(1).ToString
                    End If

                    Dim strDescription As String = "Suite: " + dt.Rows(intI)(2).ToString + ", Mud Date: " + strDateFormat
                    Dim strAuto As String = dt.Rows(intI)(0).ToString + ";" + strWMAuto

                    pdparameterlist1.Add(New DropdownParameterList1(strAuto.ToString, strDescription))
                    If intI = 0 Then
                        _selectedFirst = strAuto.ToString
                    End If
                Next
            End If

            Return pdparameterlist1
        End Function

        Private Function fillHorner2(ByRef _selectedFirst As String) As List(Of DropdownParameterList2)
            Dim pdparameterlist2 As New List(Of DropdownParameterList2)

            pdparameterlist2.Add(New DropdownParameterList2("1", "HornerPlot"))
            pdparameterlist2.Add(New DropdownParameterList2("2", "GradientPlot"))

            _selectedFirst = "1"

            Return pdparameterlist2
        End Function

        Private Function fillHorner3(ByRef _selectedFirst As String) As List(Of DropdownParameterList3)
            Dim pdparameterlist3 As New List(Of DropdownParameterList3)

            pdparameterlist3.Add(New DropdownParameterList3("1", "Horner"))
            pdparameterlist3.Add(New DropdownParameterList3("2", "HornerModified"))
            pdparameterlist3.Add(New DropdownParameterList3("3", "ShellMethod"))
            pdparameterlist3.Add(New DropdownParameterList3("4", "Average"))

            _selectedFirst = "1"

            Return pdparameterlist3
        End Function

        Private Function fillHorner4(ByRef _selectedFirst As String) As List(Of DropdownParameterList4)
            Dim pdparameterlist4 As New List(Of DropdownParameterList4)

            pdparameterlist4.Add(New DropdownParameterList4("1", "Seabed"))
            pdparameterlist4.Add(New DropdownParameterList4("2", "Surface"))

            _selectedFirst = "1"

            Return pdparameterlist4
        End Function

        Private Function fillHorner5(ByRef _selectedFirst As String, Optional ByVal _valuePlotTemp As String = "1") As List(Of DropdownParameterList5)
            Dim pdparameterlist5 As New List(Of DropdownParameterList5)

            If _valuePlotTemp = "1" Then
                pdparameterlist5.Add(New DropdownParameterList5("1", "Standard"))
                pdparameterlist5.Add(New DropdownParameterList5("2", "Correct for air and water gap"))
            Else
                pdparameterlist5.Add(New DropdownParameterList5("1", "Standard"))
            End If
            
            _selectedFirst = "1"

            Return pdparameterlist5
        End Function

        Private Function fillDataDepth(ByRef _selectedFirst As String) As List(Of DropdownDataParameterList)
            Dim pdparameterlist1 As New List(Of DropdownDataParameterList)

            Dim objWellObject As WellObject = New WellObject()
            Dim dt As DataTable = objWellObject.getDataGeomin(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)
            Dim dropDataParameterList As DropdownDataParameterList
            If dt.Rows.Count > 0 Then
                dropDataParameterList = New DropdownDataParameterList(Me, "All", " All", True)
                pdparameterlist1.Add(dropDataParameterList)
                For intI As Integer = 0 To dt.Rows.Count - 1
                    Dim strDescription As String = " " + dt.Rows(intI)(3).ToString + " - " + dt.Rows(intI)(4).ToString
                    Dim strAuto As String = dt.Rows(intI)(0).ToString

                    dropDataParameterList = New DropdownDataParameterList(Me, strAuto.ToString, strDescription, True)
                    pdparameterlist1.Add(dropDataParameterList)

                    'If intI = 0 Then
                    '    _selectedFirst = strAuto.ToString
                    'End If
                Next
                _selectedFirst = "All"
            End If

            Return pdparameterlist1
        End Function

        'Private Function fillHornerTrueOrFalse4() As List(Of DropdownParameterList4)
        '    Dim pdparameterlist4 As New List(Of DropdownParameterList4)

        '    pdparameterlist4.Add(New DropdownParameterList4("1", "True"))
        '    pdparameterlist4.Add(New DropdownParameterList4("2", "False"))


        '    Return pdparameterlist4
        'End Function

        'Private Function fillPressure1() As List(Of DropdownParameterList1)
        '    Dim pdparameterlist1 As New List(Of DropdownParameterList1)
        '    Dim objWellObject As WellObject = New WellObject()
        '    Dim dt As DataTable = objWellObject.getSuitePressure(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId)

        '    If dt.Rows.Count > 0 Then
        '        For intI As Integer = 0 To dt.Rows.Count - 1
        '            pdparameterlist1.Add(New DropdownParameterList1(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))
        '        Next
        '    End If

        '    Return pdparameterlist1
        'End Function

        'Private Function fillPressure2(ByVal suite_Id As String) As List(Of DropdownParameterList2)
        '    Dim pdparameterlist2 As New List(Of DropdownParameterList2)
        '    Dim objWellObject As WellObject = New WellObject()
        '    Dim dt As DataTable = objWellObject.getRunPressure(ucBaseEditor.MainWindow.Repository.dbConnectionString, suite_Id)

        '    If dt.Rows.Count > 0 Then
        '        For intI As Integer = 0 To dt.Rows.Count - 1
        '            pdparameterlist2.Add(New DropdownParameterList2(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))
        '        Next
        '    End If

        '    Return pdparameterlist2
        'End Function

        'Private Function fillPressure3(ByVal run_Id As String) As List(Of DropdownParameterList3)
        '    Dim pdparameterlist3 As New List(Of DropdownParameterList3)
        '    Dim objWellObject As WellObject = New WellObject()
        '    Dim dt As DataTable = objWellObject.getViewPressure(ucBaseEditor.MainWindow.Repository.dbConnectionString, run_Id)

        '    If dt.Rows.Count > 0 Then
        '        For intI As Integer = 0 To dt.Rows.Count - 1
        '            pdparameterlist3.Add(New DropdownParameterList3(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))
        '        Next
        '    End If

        '    Return pdparameterlist3
        'End Function

        Private Function fillPressure4(ByRef _selectedFirst As String) As List(Of DropdownParameterList1)
            Dim pdparameterlist1 As New List(Of DropdownParameterList1)
            Dim objWellObject As WellObject = New WellObject()

            Dim dt As DataTable = objWellObject.getViewAllPressure(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentWell.WellDefn.HoleId, ucBaseEditor.MainWindow.Repository.CurrentUser.UserId)

            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    pdparameterlist1.Add(New DropdownParameterList1(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))
                    If intI = 0 Then
                        _selectedFirst = dt.Rows(intI)(0).ToString
                    End If
                Next
            End If

            Return pdparameterlist1
        End Function

        Private Function fillMineralogyPlot8(ByRef _selectedFirst As String) As List(Of DropdownParameterList1)
            Dim pdparameterlist1 As New List(Of DropdownParameterList1)
            Dim objWellObject As WellObject = New WellObject()

            Dim dt As DataTable = objWellObject.getViewAllMineralogyPlot(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentHoleId)
            Dim dtFirst As DataTable = objWellObject.getFirstMineralogyPlot(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentHoleId)
            Dim first As String = String.Empty

            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    pdparameterlist1.Add(New DropdownParameterList1(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))

                    first = dt.Rows(0)(0).ToString

                    'If intI = 0 Then
                    '    _selectedFirst = dt.Rows(intI)(0).ToString
                    'End If

                    If dtFirst.Rows.Count > 0 Then
                        If dtFirst.Rows(0)(0).ToString = dt.Rows(intI)(0).ToString Then
                            _selectedFirst = dt.Rows(intI)(0).ToString
                        End If
                    End If
                Next

                If _selectedFirst = String.Empty Then
                    _selectedFirst = first
                End If
            End If

            Return pdparameterlist1
        End Function

        Private Function fillOrganicsPlot9(ByRef _selectedFirst As String) As List(Of DropdownParameterList1)
            Dim pdparameterlist1 As New List(Of DropdownParameterList1)
            Dim objWellObject As WellObject = New WellObject()

            Dim dt As DataTable = objWellObject.getViewAllOrganicPlot(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentHoleId)
            Dim dtFirst As DataTable = objWellObject.getFirstOrganicPlot(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentHoleId)
            Dim first As String = String.Empty

            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    pdparameterlist1.Add(New DropdownParameterList1(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))

                    first = dt.Rows(0)(0).ToString

                    If dtFirst.Rows.Count > 0 Then
                        If dtFirst.Rows(0)(0).ToString = dt.Rows(intI)(0).ToString Then
                            _selectedFirst = dt.Rows(intI)(0).ToString
                        End If
                    End If


                    'If intI = 0 Then
                    '    _selectedFirst = dt.Rows(intI)(0).ToString
                    'End If
                Next

                If _selectedFirst = String.Empty Then
                    _selectedFirst = first
                End If
            End If

            Return pdparameterlist1
        End Function

        Private Function fillTDCView(ByRef _selectedFirst As String) As List(Of DropdownParameterList1)
            Dim pdparameterlist1 As New List(Of DropdownParameterList1)
            Dim objWellObject As WellObject = New WellObject()

            Dim dt As DataTable = objWellObject.getViewAllTDC(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentHoleId)
            Dim dtFirst As DataTable = objWellObject.getFirstTDC(ucBaseEditor.MainWindow.Repository.dbConnectionString, ucBaseEditor.MainWindow.Repository.CurrentHoleId)
            Dim first As String = String.Empty

            If dt.Rows.Count > 0 Then
                For intI As Integer = 0 To dt.Rows.Count - 1
                    pdparameterlist1.Add(New DropdownParameterList1(dt.Rows(intI)(0).ToString, dt.Rows(intI)(1).ToString))

                    first = dt.Rows(0)(0).ToString

                    'If intI = 0 Then
                    '    _selectedFirst = dt.Rows(intI)(0).ToString
                    'End If

                    If dtFirst.Rows.Count > 0 Then
                        If dtFirst.Rows(0)(0).ToString = dt.Rows(intI)(0).ToString Then
                            _selectedFirst = dt.Rows(intI)(0).ToString
                        End If
                    End If
                Next

                If _selectedFirst = String.Empty Then
                    _selectedFirst = first
                End If
            End If

            Return pdparameterlist1
        End Function

        Private Function fillPressure5(ByVal view_id As String) As String
            Dim objWellObject As WellObject = New WellObject()
            Dim str As String = objWellObject.getSuiteRunKeyPressure(ucBaseEditor.MainWindow.Repository.dbConnectionString, view_id)

            Return str
        End Function





        'Private Sub _eventListBoxList1_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _eventListBoxList1.PropertyChanged
        '    If e.PropertyName = "IsCheckedList" Then
        '        MessageBox.Show("Oh My Good")
        '    End If
        'End Sub

        'Private Sub _eventListBoxList1_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _eventListBoxList1.PropertyChanged
        '    If e.PropertyName = "IsCheckedList" Then
        '        MessageBox.Show("Oh My Good")
        '    End If
        'End Sub

        'Private Sub _eventListBoxList1_Handler() Handles _eventListBoxList1.Handler
        '    MessageBox.Show("Tolong ah muncul")
        'End Sub

        Private Sub _eventListBoxList1_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _eventListBoxList1.PropertyChanged
            If e.PropertyName = "IsCheckedList" Then
                DDCustomParameter = getUserSetKey(FillListBoxList.ArrayKey)
            End If
            'MessageBox.Show("Tolong ah muncul")
        End Sub

        Friend Sub UpdateComboBoxSelection(ByVal ddKey As String, ByVal ddIsSelected As Boolean)
            'di parent
            'Dim parameterKey As String = String.Empty
            Dim parameterKey As System.Text.StringBuilder = New System.Text.StringBuilder

            Dim dd As IList(Of DropdownDataParameterList) = DDParameterDataList

            If ddKey = "All" Then
                For Each hasil As DropdownDataParameterList In dd
                    If hasil.DropdownParameterDataKey <> "All" Then
                        hasil.IsSelected = ddIsSelected
                    End If
                Next
            End If

            For Each hasil As DropdownDataParameterList In dd
                If hasil.DropdownParameterDataKey <> "All" Then
                    'If Not hasil.IsSelected Then
                    '    parameterKey.Append(hasil.DropdownParameterDataKey & ";")
                    '    'parameterKey = parameterKey & hasil.DropdownParameterDataKey & ";"
                    'End If
                    If hasil.IsSelected Then
                        parameterKey.Append(hasil.DropdownParameterDataKey & ";")
                    End If
                End If
            Next

            Dim flagParam As Boolean = False
            If parameterKey.ToString <> String.Empty Then
                flagParam = True
                'parameterKey = Left(parameterKey.ToString, Len(parameterKey.ToString) - 1)
            End If


            Dim arlCustomParameterText As String() = Split(DDCustomParameter, Chr(13))
            Dim strParameterText As String = String.Empty

            If customTypeKeyOriginal = "7" Then
                Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(16), "=")
                If flagParam Then
                    arlCustomParameterText(16) = arlCustomParameterTextDetail(0) & "=" & Left(parameterKey.ToString, Len(parameterKey.ToString) - 1)
                Else
                    arlCustomParameterText(16) = arlCustomParameterTextDetail(0) & "="
                End If

            ElseIf customTypeKeyOriginal = "8" Then
                Dim arlCustomParameterTextDetail As String() = Split(arlCustomParameterText(7), "=")
                If flagParam Then
                    arlCustomParameterText(7) = arlCustomParameterTextDetail(0) & "=" & Left(parameterKey.ToString, Len(parameterKey.ToString) - 1)
                Else
                    arlCustomParameterText(7) = arlCustomParameterTextDetail(0) & "="
                End If
            End If

            For intI As Integer = 0 To arlCustomParameterText.Count - 1
                strParameterText = strParameterText & arlCustomParameterText(intI) & Chr(13)
            Next

            strParameterText = Mid(strParameterText, 1, Len(strParameterText) - 1)

            DDCustomParameter = strParameterText

            NotifyPropertyChanged("DDParameterDataList_SelectedText")
        End Sub
    End Class
End Namespace

