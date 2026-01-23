Imports System.Xml
Imports Microsoft.Reporting.WebForms

Public Class frmReporteDescarBD
    Inherits System.Web.UI.Page


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        Dim path As String
        Dim parametro As New Microsoft.Reporting.WebForms.ReportParameter
        Dim params As New List(Of ReportParameter)
        Dim vl_xConfig As New XmlDocument()
        Dim vl_sUserRP, vl_spsswRP, vl_sDomainRP, vl_sServidorRP As String
        Dim vl_sVisible As Boolean

        Try

            Me.Header.Title = Session("titulo")

            If (Not IsPostBack) Then

                path = "/FFincap/DescargaBD"

                vl_xConfig.Load(Request.PhysicalApplicationPath & "\XmlConfiguracion.xml")
                vl_sUserRP = vl_xConfig.DocumentElement.SelectSingleNode("USERRP").InnerText

                vl_spsswRP = vl_xConfig.DocumentElement.SelectSingleNode("PASSWRP").InnerText
                vl_sDomainRP = vl_xConfig.DocumentElement.SelectSingleNode("DOMAINRP").InnerText
                vl_sServidorRP = vl_xConfig.DocumentElement.SelectSingleNode("SERVIDORRP").InnerText

                Me.ReportViewer1.ProcessingMode = ProcessingMode.Remote
                Me.ReportViewer1.ServerReport.Timeout = -1
                Me.ReportViewer1.ServerReport.ReportServerUrl = New Uri(vl_sServidorRP)
                Me.ReportViewer1.ServerReport.ReportPath = path
                Me.ReportViewer1.ServerReport.ReportServerCredentials = New ReportVererCredentials(vl_sUserRP, vl_spsswRP, "") ', vl_sDomainRP)

                vl_sVisible = True

            End If

        Catch ex As Exception
            Session("MensajeError") = ex.Message
            Session("OpcionError") = "Reporte -- Page_Load"
            Response.Redirect("~/frmError.aspx")
        End Try

    End Sub

End Class