Option Strict Off

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Text
Imports System.Configuration
'Imports RWeb.Infrastructure.Configuration

Namespace TextUtility
    Public Class ReportingSection
        Inherits ConfigurationSection

        Private Const SECTION_NAME As String = "ApplicationSection"
        Public Shared ReadOnly Property SectionName As String
            Get
                Return SECTION_NAME
            End Get
        End Property

        Public Overrides Function IsReadOnly() As Boolean
            Return False
        End Function

        <ConfigurationProperty("Setting")> _
        Public ReadOnly Property Setting As ReportingSectionElement
            Get
                Return IIf(Me("Setting") Is Nothing, New ReportingSectionElement(), CType(Me("Setting"), ReportingSectionElement))
            End Get
        End Property
    End Class

    
    Public Class ReportingSectionElement
        Inherits ConfigurationElement

        <ConfigurationProperty("WellReportPath", DefaultValue:="")> _
        Public Property WellReportPath As String
            Set(value As String)
                Me("WellReportPath") = value
            End Set
            Get
                Return CStr(Me("WellReportPath"))
            End Get
        End Property

    End Class
End Namespace
