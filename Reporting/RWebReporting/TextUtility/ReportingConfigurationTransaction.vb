


Namespace TextUtility
    Public Class ReportingConfigurationTransaction
        Inherits ReportingConfiguration

        Shared _current As ReportingConfigurationTransaction
        Public Shared ReadOnly Property Current As ReportingConfigurationTransaction
            Get
                If _current Is Nothing Then
                    _current = New ReportingConfigurationTransaction()
                End If
                Return _current
            End Get
        End Property

        Public Overrides Sub Load(fileName As String)
            MyBase.Load(fileName)
            getReportingSetting()
        End Sub

        Private Sub getReportingSetting()
            _reportingSection = CType(LoadSection(ReportingSection.SectionName), ReportingSection)
            If _reportingSection Is Nothing Then
                _reportingSection = New ReportingSection
                MyBase.AddSection(ReportingSection.SectionName, _reportingSection)
            End If
        End Sub

        Private _reportingSection As ReportingSection
        Public Property ReportingSection As ReportingSection
            Set(value As ReportingSection)
                _reportingSection = value
            End Set
            Get
                Return _reportingSection
            End Get
        End Property


    End Class
End Namespace
