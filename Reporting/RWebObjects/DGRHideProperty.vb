Imports System.ComponentModel

<CLSCompliant(True)>
Public Class DGRHideProperty
    Implements INotifyPropertyChanged


    'Public Sub New(ByVal pFS As Boolean, ByVal pMS As Boolean, ByVal pSS As Boolean, ByVal pGS As Boolean _
    '               , ByVal pLS As Boolean, ByVal pWS As Boolean, ByVal pFPS As Boolean, ByVal pFTS As Boolean _
    '               , ByVal pRS As Boolean, ByVal pMWDS As Boolean, ByVal pCS As Boolean, ByVal pS As Boolean)

    '    _hideDGR_FS = pFS
    '    _hideDGR_MS = pMS
    '    _hideDGR_SS = pSS
    '    _hideDGR_GS = pGS

    '    _hideDGR_LS = pLS
    '    _hideDGR_WS = pWS
    '    _hideDGR_FPS = pFPS
    '    _hideDGR_FTS = pFTS

    '    _hideDGR_RS = pRS
    '    _hideDGR_MWDS = pMWDS
    '    _hideDGR_CS = pCS
    '    _hideDGR_S = pS
    'End Sub

    Public Sub New()

    End Sub


    'Fluorescence Section
    Private _hideDGR_FS As Boolean
    Public Property HideDGR_FS() As Boolean
        Get
            Return _hideDGR_FS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_FS Then
                _hideDGR_FS = value
                Me.OnPropertyChanged("HideDGR_FS")
            End If
        End Set
    End Property

    'Mudlogging Section
    Private _hideDGR_MS As Boolean
    Public Property HideDGR_MS() As Boolean
        Get
            Return _hideDGR_MS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_MS Then
                _hideDGR_MS = value
                Me.OnPropertyChanged("HideDGR_MS")
            End If
        End Set
    End Property

    'Sampling Section
    Private _hideDGR_SS As Boolean
    Public Property HideDGR_SS() As Boolean
        Get
            Return _hideDGR_SS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_SS Then
                _hideDGR_SS = value
                Me.OnPropertyChanged("HideDGR_SS")
            End If
        End Set
    End Property

    'Gas Section
    Private _hideDGR_GS As Boolean
    Public Property HideDGR_GS() As Boolean
        Get
            Return _hideDGR_GS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_GS Then
                _hideDGR_GS = value
                Me.OnPropertyChanged("HideDGR_GS")
            End If
        End Set
    End Property


    'Lithology Section
    Private _hideDGR_LS As Boolean
    Public Property HideDGR_LS() As Boolean
        Get
            Return _hideDGR_LS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_LS Then
                _hideDGR_LS = value
                Me.OnPropertyChanged("HideDGR_LS")
            End If
        End Set
    End Property

    'Wireline Section
    Private _hideDGR_WS As Boolean
    Public Property HideDGR_WS() As Boolean
        Get
            Return _hideDGR_WS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_WS Then
                _hideDGR_WS = value
                Me.OnPropertyChanged("HideDGR_WS")
            End If
        End Set
    End Property

    'Fm Pressure Section
    Private _hideDGR_FPS As Boolean
    Public Property HideDGR_FPS() As Boolean
        Get
            Return _hideDGR_FPS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_FPS Then
                _hideDGR_FPS = value
                Me.OnPropertyChanged("HideDGR_FPS")
            End If
        End Set
    End Property

    'Formation Tops Section
    Private _hideDGR_FTS As Boolean
    Public Property HideDGR_FTS() As Boolean
        Get
            Return _hideDGR_FTS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_FTS Then
                _hideDGR_FTS = value
                Me.OnPropertyChanged("HideDGR_FTS")
            End If
        End Set
    End Property


    'Remarks Section
    Private _hideDGR_RS As Boolean
    Public Property HideDGR_RS() As Boolean
        Get
            Return _hideDGR_RS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_RS Then
                _hideDGR_RS = value
                Me.OnPropertyChanged("HideDGR_RS")
            End If
        End Set
    End Property

    'MWD Section
    Private _hideDGR_MWDS As Boolean
    Public Property HideDGR_MWDS() As Boolean
        Get
            Return _hideDGR_MWDS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_MWDS Then
                _hideDGR_MWDS = value
                Me.OnPropertyChanged("HideDGR_MWDS")
            End If
        End Set
    End Property

    'Calcimetry Section
    Private _hideDGR_CS As Boolean
    Public Property HideDGR_CS() As Boolean
        Get
            Return _hideDGR_CS
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_CS Then
                _hideDGR_CS = value
                Me.OnPropertyChanged("HideDGR_CS")
            End If
        End Set
    End Property

    'Survey
    Private _hideDGR_S As Boolean
    Public Property HideDGR_S() As Boolean
        Get
            Return _hideDGR_S
        End Get
        Set(ByVal value As Boolean)
            If value <> _hideDGR_S Then
                _hideDGR_S = value
                Me.OnPropertyChanged("HideDGR_S")
            End If
        End Set
    End Property



    Public Event PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Implements INotifyPropertyChanged.PropertyChanged
    Private Sub OnPropertyChanged(ByVal propertyName As String)
        RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
    End Sub
End Class
