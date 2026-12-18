Imports System.ComponentModel
Imports RWebObjects

Namespace ViewModels.ProjectSelection
    Public Class SelectDGRHideUserControlViewModel
        Inherits ViewModelBase

        Private WithEvents _Parameter As DGRHideProperty

        'Public Sub New(ByVal parameter As DGRHideProperty)
        '    _Parameter = parameter
        'End Sub

        'Fluorescence Section
        Public Property IsCheckedFS As Boolean
            Get
                Return _Parameter.HideDGR_FS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_FS Then
                    _Parameter.HideDGR_FS = value
                    Me.NotifyPropertyChanged("IsChecked")
                End If
            End Set
        End Property

        'Mudlogging Section
        Public Property IsCheckedMS As Boolean
            Get
                Return _Parameter.HideDGR_MS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_MS Then
                    _Parameter.HideDGR_MS = value
                    Me.NotifyPropertyChanged("IsCheckedMS")
                End If
            End Set
        End Property

        'Sampling Section
        Public Property IsCheckedSS As Boolean
            Get
                Return _Parameter.HideDGR_SS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_SS Then
                    _Parameter.HideDGR_SS = value
                    Me.NotifyPropertyChanged("IsCheckedSS")
                End If
            End Set
        End Property

        'Gas Section
        Public Property IsCheckedGS As Boolean
            Get
                Return _Parameter.HideDGR_GS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_GS Then
                    _Parameter.HideDGR_GS = value
                    Me.NotifyPropertyChanged("IsCheckedGS")
                End If
            End Set
        End Property


        'Lithology Section
        Public Property IsCheckedLS As Boolean
            Get
                Return _Parameter.HideDGR_LS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_LS Then
                    _Parameter.HideDGR_LS = value
                    Me.NotifyPropertyChanged("IsCheckedLS")
                End If
            End Set
        End Property

        'Wireline Section
        Public Property IsCheckedWS As Boolean
            Get
                Return _Parameter.HideDGR_WS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_WS Then
                    _Parameter.HideDGR_WS = value
                    Me.NotifyPropertyChanged("IsCheckedWS")
                End If
            End Set
        End Property

        'Fm Pressure Section
        Public Property IsCheckedFPS As Boolean
            Get
                Return _Parameter.HideDGR_FPS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_FPS Then
                    _Parameter.HideDGR_FPS = value
                    Me.NotifyPropertyChanged("IsCheckedFPS")
                End If
            End Set
        End Property

        'Formation Tops Section
        Public Property IsCheckedFTS As Boolean
            Get
                Return _Parameter.HideDGR_FTS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_FTS Then
                    _Parameter.HideDGR_FTS = value
                    Me.NotifyPropertyChanged("IsCheckedFTS")
                End If
            End Set
        End Property


        'Remarks Section
        Public Property IsCheckedRS As Boolean
            Get
                Return _Parameter.HideDGR_RS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_RS Then
                    _Parameter.HideDGR_RS = value
                    Me.NotifyPropertyChanged("IsCheckedRS")
                End If
            End Set
        End Property

        'MWD Section
        Public Property IsCheckedMWDS As Boolean
            Get
                Return _Parameter.HideDGR_MWDS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_MWDS Then
                    _Parameter.HideDGR_MWDS = value
                    Me.NotifyPropertyChanged("IsCheckedMWDS")
                End If
            End Set
        End Property

        'Calcimetry Section
        Public Property IsCheckedCS As Boolean
            Get
                Return _Parameter.HideDGR_CS
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_CS Then
                    _Parameter.HideDGR_CS = value
                    Me.NotifyPropertyChanged("IsCheckedCS")
                End If
            End Set
        End Property

        'Survey
        Public Property IsCheckedS As Boolean
            Get
                Return _Parameter.HideDGR_S
            End Get
            Set(ByVal value As Boolean)
                If value <> _Parameter.HideDGR_S Then
                    _Parameter.HideDGR_S = value
                    Me.NotifyPropertyChanged("IsCheckedS")
                End If
            End Set
        End Property

        Private Sub _Parameter_PropertyChanged(ByVal sender As Object, ByVal e As System.ComponentModel.PropertyChangedEventArgs) Handles _Parameter.PropertyChanged
            Select Case e.PropertyName
                Case "HideDGR_FS"
                    Me.NotifyPropertyChanged("IsChecked")
                Case "HideDGR_MS"
                    Me.NotifyPropertyChanged("IsCheckedMS")
                Case "HideDGR_SS"
                    Me.NotifyPropertyChanged("IsCheckedSS")
                Case "HideDGR_GS"
                    Me.NotifyPropertyChanged("IsCheckedGS")

                Case "HideDGR_LS"
                    Me.NotifyPropertyChanged("IsCheckedLS")
                Case "HideDGR_WS"
                    Me.NotifyPropertyChanged("IsCheckedWS")
                Case "HideDGR_FPS"
                    Me.NotifyPropertyChanged("IsCheckedFPS")
                Case "HideDGR_FTS"
                    Me.NotifyPropertyChanged("IsCheckedFTS")

                Case "HideDGR_RS"
                    Me.NotifyPropertyChanged("IsCheckedRS")
                Case "HideDGR_MWDS"
                    Me.NotifyPropertyChanged("IsCheckedMWDS")
                Case "HideDGR_CS"
                    Me.NotifyPropertyChanged("IsCheckedCS")
                Case "HideDGR_S"
                    Me.NotifyPropertyChanged("IsCheckedS")

            End Select
        End Sub
    End Class
End Namespace
