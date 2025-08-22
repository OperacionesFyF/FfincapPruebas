Imports Microsoft.VisualBasic
Imports Microsoft.Reporting.WebForms
Imports System.Security.Principal

Public Class ReportVererCredentials
    Implements IReportServerCredentials

    Private userName As String
    Private password As String
    Private domain As String

    Public Sub New(ByVal iuserName As String, ByVal ipassword As String, ByVal idomain As String)

        Try
            userName = iuserName
            password = ipassword
            domain = idomain
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error." & ex.Message)
        End Try

    End Sub

    Public ReadOnly Property ImpersonationUser() As System.Security.Principal.WindowsIdentity Implements Microsoft.Reporting.WebForms.IReportServerCredentials.ImpersonationUser

        Get
            Return Nothing
        End Get

    End Property

    Public ReadOnly Property NetworkCredentials() As System.Net.ICredentials Implements Microsoft.Reporting.WebForms.IReportServerCredentials.NetworkCredentials

        Get
            Return New Net.NetworkCredential(userName, password, domain)
        End Get

    End Property

    Public Function GetFormsCredentials(ByRef authCookie As System.Net.Cookie, ByRef iuserName As String, ByRef ipassword As String, ByRef iauthority As String) As Boolean Implements Microsoft.Reporting.WebForms.IReportServerCredentials.GetFormsCredentials

        Try

            iuserName = userName
            ipassword = password
            iauthority = domain
            Return Nothing

        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error." & ex.Message)
        End Try

    End Function

End Class