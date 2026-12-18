Option Strict Off

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Text
Imports SysConfig = System.Configuration


Namespace TextUtility
    Public Class ReportingConfiguration
        Inherits SysConfig.ConfigurationElement

        Private config As SysConfig.Configuration

        Dim _isLoaded As Boolean = False
        Public Property IsLoaded() As Boolean
            Get
                Return _isLoaded
            End Get
            Set(ByVal value As Boolean)
                _isLoaded = value
            End Set
        End Property

        

        Public Overridable Sub Load(fileName As String)
            Dim fileMap = New SysConfig.ExeConfigurationFileMap()
            fileMap.ExeConfigFilename = fileName
            config = SysConfig.ConfigurationManager.OpenMappedExeConfiguration(fileMap, SysConfig.ConfigurationUserLevel.None)
            _isLoaded = True
        End Sub

        Private Sub throwIfNotInitialized()
            If config Is Nothing Then
                Throw New Exception("Configuration is not loaded.")
            End If
        End Sub

        Public Sub Save()
            throwIfNotInitialized()
            config.Save(SysConfig.ConfigurationSaveMode.Full)
        End Sub

        Public Sub SaveAs(fileName As String)
            throwIfNotInitialized()
            config.SaveAs(fileName, SysConfig.ConfigurationSaveMode.Full)
        End Sub

        Public Function LoadSection(sectionName As String) As ReportingSection
            throwIfNotInitialized()
            Return config.GetSection(sectionName)
        End Function

        Public Sub AddSection(sectionName As String, section As ReportingSection)
            throwIfNotInitialized()
            config.Sections.Add(sectionName, section)
        End Sub

        Public Sub AddKey(key As String, value As String)
            throwIfNotInitialized()
            config.AppSettings.Settings.Add(New SysConfig.KeyValueConfigurationElement(key, value))
        End Sub

        Public Function GetKey(key As String) As String
            throwIfNotInitialized()
            Return config.AppSettings.Settings(key).Value
        End Function
    End Class
End Namespace
