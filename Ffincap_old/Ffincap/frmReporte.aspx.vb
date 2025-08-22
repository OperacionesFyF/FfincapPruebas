Imports Microsoft.Reporting.WebForms
Imports System.Xml

Public Class frmReporte
    Inherits System.Web.UI.Page

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Dim vl_xConfig As New XmlDocument()
        Dim vl_sUserRP, vl_spsswRP, vl_sDomainRP, vl_sServidorRP As String
        Dim vl_sVisible As Boolean = True

        Try
            Me.Header.Title = Session("titulo")

            If (Not IsPostBack) Then

                Dim path As String = TryCast(Session("ReportePath"), String)
                Dim parametros As Dictionary(Of String, Object) = TryCast(Session("ParametrosReporte"), Dictionary(Of String, Object))

                If String.IsNullOrEmpty(path) OrElse parametros Is Nothing Then
                    Throw New Exception("No se encontraron parámetros para generar el reporte.")
                End If


                vl_xConfig.Load(Request.PhysicalApplicationPath & "\XmlConfiguracion.xml")
                vl_sUserRP = vl_xConfig.DocumentElement.SelectSingleNode("USERRP").InnerText
                vl_spsswRP = vl_xConfig.DocumentElement.SelectSingleNode("PASSWRP").InnerText
                vl_sDomainRP = vl_xConfig.DocumentElement.SelectSingleNode("DOMAINRP").InnerText
                vl_sServidorRP = vl_xConfig.DocumentElement.SelectSingleNode("SERVIDORRP").InnerText


                Me.ReportViewer1.ProcessingMode = ProcessingMode.Remote
                Me.ReportViewer1.ServerReport.Timeout = -1
                Me.ReportViewer1.ServerReport.ReportServerUrl = New Uri(vl_sServidorRP)
                Me.ReportViewer1.ServerReport.ReportPath = path
                Me.ReportViewer1.ServerReport.ReportServerCredentials =
                    New ReportVererCredentials(vl_sUserRP, vl_spsswRP, "")


                Dim params As New List(Of ReportParameter)
                For Each kvp In parametros
                    Dim parametro As New ReportParameter(kvp.Key, kvp.Value.ToString())
                    params.Add(parametro)
                Next

                If params.Count > 0 Then
                    Me.ReportViewer1.ServerReport.SetParameters(params)
                End If

                Me.ReportViewer1.ShowParameterPrompts = False


            End If

        Catch ex As Exception
            Session("MensajeError") = ex.Message
            Session("OpcionError") = "Reporte -- Page_Load"
            Response.Redirect("~/frmError.aspx")
        End Try
    End Sub


End Class