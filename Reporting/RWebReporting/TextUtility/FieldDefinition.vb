Option Strict Off

Imports System.Data.Linq.Mapping
Imports System.Collections.ObjectModel
Imports System.Data
Imports System.ComponentModel
Imports RWebReporting.State
Imports TXTextControl.DocumentServer.Fields

Imports RWebObjects

Namespace TextUtility
    Public Class FieldDefinition
        Implements INotifyPropertyChanged

        Private _columnHeader As String
        Private _include As Boolean
        Private _defaultFormat As String
        Private _internalUnitID As Integer
        Private _suffix As String
        Private _appendSuffix As Boolean

        Public Sub New()

        End Sub

        Public Event PropertyChanged(ByVal sender As Object, ByVal e As PropertyChangedEventArgs) Implements INotifyPropertyChanged.PropertyChanged
        Private Sub OnPropertyChanged(ByVal propertyName As String)
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(propertyName))
        End Sub



        Public ReadOnly Property Repository() As DataRepository
            Get
                Return DirectCast(Application.Current.MainWindow, RWebReportingWindow).Repository
            End Get
        End Property

        Public Sub New(ByVal pos As Integer, ByVal source As MetaDataMember)
            ColumnName = source.Name
            ColumnHeader = source.Name.Replace("_", " ")
            TableName = source.DeclaringType.Name
            Position = pos
            Include = False
            Mapped = True
            Text = String.Format("<<{0}>>", ColumnName)

        End Sub

        Public ReadOnly Property DisplayColumnHeader() As String
            Get
                If Not String.IsNullOrEmpty(Suffix) Then
                    Return ColumnHeader + " " + Suffix
                Else
                    Return ColumnHeader
                End If
            End Get
        End Property

        Public Sub New(ByVal source As MetaDataMember)
            ColumnName = source.Name
            ColumnHeader = source.Name.Replace("_", " ")
            TableName = source.DeclaringType.Name
            DataType = source.Type
            DefaultFormat = GetDefaultFormat()

            Include = False
            Mapped = True
            Text = String.Format("<<{0}>>", ColumnName)

        End Sub

        Public Sub New(ByVal source As BaseProperty)
            ColumnName = source.PropertyName
            ColumnHeader = source.DisplayName
            TableName = source.ParentName
            LookupKey = source.LookupKey




            DataType = GetType(String)
            DefaultFormat = source.ReportFormat

            'Add YFC 20120705
            If TableName.EndsWith("CrossTab") Then
                Include = True
            Else
                Include = False
            End If

            Mapped = True
            Text = String.Format("<<{0}>>", ColumnName)

        End Sub




        Public Sub New(ByVal fs As FieldState)
            TextFieldID = fs.TextFieldID
            ColumnName = fs.ColumnName
            TableName = fs.TableName
            ColumnHeader = fs.ColumnHeader
            DefaultFormat = fs.DefaultFormat
            LookupKey = fs.LookupKey
            Position = fs.Position
            Suffix = fs.Suffix
            AppendSuffix = fs.AppendSuffix

            Include = True
            Mapped = True
            Text = String.Format("<<{0}>>", ColumnName)

        End Sub


        Public Function ReturnCopy() As FieldDefinition
            Dim fd As New FieldDefinition
            With fd
                .TextFieldID = Me.TextFieldID
                .ColumnName = Me.ColumnName
                .ColumnHeader = Me.ColumnHeader
                .Position = Me.Position
                .Include = Me.Include
                .TableName = Me.TableName
                .Text = Me.Text
                .Mapped = Me.Mapped
                .DataType = Me.DataType
                .DefaultFormat = Me.DefaultFormat
                ._internalUnitID = Me._internalUnitID
                .UomType = Me.UomType
                .LookupKey = Me.LookupKey
                .Suffix = Me.Suffix
                .AppendSuffix = Me.AppendSuffix
            End With
            Return fd
        End Function

        Public Sub New(ByVal mfield As MergeField)
            'Format is Format<:>Unit

            Dim parms As String() = mfield.Name.Split("~")


            Dim i As Integer = parms(0).LastIndexOf(".")

            TableName = parms(0).Substring(0, i)
            ColumnName = parms(0).Substring(i + 1)

            DefaultFormat = parms(1)
            LookupKey = parms(2)
            'TextFieldID = mfield.
            Position = 0
            Include = True
            Mapped = True
            Text = String.Format("<<{0}>>", ColumnName)

        End Sub


        Public ReadOnly Property MergeFieldParameters() As String
            Get
                Return "~" + DefaultFormat + "~" + LookupKey
            End Get
        End Property

        Public Property LookupKey() As String
        Public Property DataType() As System.Type
        Public Property DefaultFormat() As String
            Get
                Return _defaultFormat
            End Get
            Set(ByVal value As String)
                If value <> _defaultFormat Then
                    _defaultFormat = value
                    OnPropertyChanged("DefaultFormat")
                End If
            End Set
        End Property
        Public Property Position() As Integer
        Public Property TextFieldID() As Integer
        Public Property Include() As Boolean
            Get
                Return _include
            End Get
            Set(ByVal value As Boolean)
                If value <> _include Then
                    _include = value
                    OnPropertyChanged("Include")
                End If
            End Set
        End Property
        Public Property ColumnName() As String
        Public Property ColumnHeader() As String
            Get
                Return _columnHeader
            End Get
            Set(ByVal value As String)
                If value <> _columnHeader Then
                    _columnHeader = value
                    OnPropertyChanged("ColumnHeader")
                End If
            End Set
        End Property
        Public Property Suffix() As String
            Get
                Return _suffix
            End Get
            Set(ByVal value As String)
                If value <> _suffix Then
                    _suffix = value
                    OnPropertyChanged("Suffix")
                End If
            End Set
        End Property
        Public Property AppendSuffix As Boolean
            Get
                Return _appendSuffix
            End Get
            Set(ByVal value As Boolean)
                If value <> _appendSuffix Then
                    _appendSuffix = value
                    OnPropertyChanged("AppendSuffix")
                End If
            End Set
        End Property
        Public Property TableName() As String
        Public Property Mapped() As Boolean = True
        Public Property Text() As String
        Public Property UomType() As String

        Public Shared Function GenerateDefinitions(ByVal tbl As MetaTable) As ObservableCollection(Of FieldDefinition)
            Dim col As New ObservableCollection(Of FieldDefinition)
            For Each m As MetaDataMember In tbl.RowType.DataMembers
                If validDocumentProperty(m) Then
                    Dim fieldDef As New FieldDefinition(m)
                    col.Add(fieldDef)
                End If
            Next
            Return col
        End Function

        Public Shared Function GenerateDefinitions(ByVal member As MetaDataMember) As ObservableCollection(Of FieldDefinition)
            Dim col As New ObservableCollection(Of FieldDefinition)

            If validDocumentProperty(member) Then
                Dim fieldDef As New FieldDefinition(member)
                fieldDef.Include = True
                col.Add(fieldDef)
            End If

            Return col
        End Function

        Public Shared Function GenerateDefinitions(ByVal selectedProperty As BaseProperty) As ObservableCollection(Of FieldDefinition)
            Dim col As New ObservableCollection(Of FieldDefinition)

            Dim fieldDef As New FieldDefinition(selectedProperty)
            fieldDef.Include = True
            col.Add(fieldDef)

            Return col
        End Function


        Public Shared Function GenerateDefinitions(ByVal bc As BaseClass) As ObservableCollection(Of FieldDefinition)
            Return New ObservableCollection(Of FieldDefinition)(From bp In bc.PropertyList
                                                                Select New FieldDefinition(bp))
        End Function



        Private Shared Function validDocumentProperty(ByVal member As MetaDataMember) As Boolean
            Dim include As Boolean = True
            'skip associations
            If member.IsAssociation Then
                include = False
            End If
            'skip any guids ...and keys?
            If member.Type.Equals(GetType(System.Guid)) OrElse member.Type.Equals(GetType(System.Nullable(Of Guid))) Then
                include = False
            End If
            'skip primary keys
            If member.IsPrimaryKey Then
                include = False
            End If
            Return include
        End Function

        Private Function GetDefaultFormat() As String
            If DataType.Equals(GetType(System.String)) Then
                Return String.Empty
            ElseIf DataType.Equals(GetType(System.Nullable(Of Char))) Then
                Return String.Empty
            ElseIf DataType.Equals(GetType(System.Double)) Then
                Return "0.0"
            ElseIf DataType.Equals(GetType(System.Nullable(Of Double))) Then
                Return "0.0"
            ElseIf DataType.Equals(GetType(System.Decimal)) Then
                Return "0.0"
            ElseIf DataType.Equals(GetType(System.Nullable(Of Decimal))) Then
                Return "0.0"
            ElseIf DataType.Equals(GetType(System.Int32)) Then
                Return "0"
            ElseIf DataType.Equals(GetType(System.Nullable(Of Int32))) Then
                Return "0"
            ElseIf DataType.Equals(GetType(System.DateTime)) Then
                Return "dd/MMM/yyyy"
            ElseIf DataType.Equals(GetType(System.Nullable(Of DateTime))) Then
                Return "dd/MMM/yyyy"
            ElseIf DataType.Equals(GetType(System.Guid)) Then
                Return String.Empty
            ElseIf DataType.Equals(GetType(System.Nullable(Of Guid))) Then
                Return String.Empty
            ElseIf DataType.Equals(GetType(System.Boolean)) Then
                Return String.Empty
            ElseIf DataType.Equals(GetType(System.Nullable(Of Boolean))) Then
                Return String.Empty
            End If

            Return String.Empty
        End Function

        Private theFormatter As New AgileDateProvider

        Public Function GetFormattedValue(ByVal sourceValue As Object) As String
            Dim formattedValue As String = String.Empty
            'YFC 2024231 update jika di table telematry coloumn PulserPowerType atau coloumn ToolPower null maka diisi "Battery And Turbine"
            If sourceValue Is Nothing OrElse IsDBNull(sourceValue) Then
                If Me.ColumnName = "PulserPowerType" OrElse Me.ColumnName = "ToolPower" Then
                    Return "Battery And Turbine"
                Else
                    Return formattedValue
                End If
                'Return formattedValue
            End If


            If Not String.IsNullOrEmpty(DefaultFormat) Then
                Dim format As String = "{0:" + DefaultFormat + "}"


                If TypeOf (sourceValue) Is DateTime OrElse TypeOf (sourceValue) Is Date Then
                    formattedValue = String.Format(theFormatter, format, sourceValue)
                Else
                    formattedValue = String.Format(format, sourceValue)
                End If
            Else
                If TypeOf sourceValue Is Boolean Then
                    If sourceValue Then
                        If Me.ColumnName = "PulserPowerType" OrElse Me.ColumnName = "ToolPower" Then
                            Return "Battery"
                        Else
                            Return "Yes"
                        End If

                    Else
                        If Me.ColumnName = "PulserPowerType" OrElse Me.ColumnName = "ToolPower" Then
                            Return "Turbine"
                        Else
                            Return "No"
                        End If

                    End If
                Else
                    formattedValue = sourceValue.ToString
                End If

            End If

            If AppendSuffix AndAlso Not String.IsNullOrEmpty(Suffix) Then
                formattedValue += " " + Suffix
            End If
            Return formattedValue
        End Function
    End Class
End Namespace