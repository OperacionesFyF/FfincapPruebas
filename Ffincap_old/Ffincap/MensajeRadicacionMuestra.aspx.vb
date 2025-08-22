Public Class MensajeRadicacionMuestra
    Inherits System.Web.UI.Page

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        Try

            Dim numRadWeb As String
            Dim fecIniIncapRadi As String
            Dim fecFinIncapRadi As String
            Dim diasIncapRadi As String

            If Not IsPostBack Then

                numRadWeb = Request.QueryString.Item("numRadWeb")
                fecIniIncapRadi = Request.QueryString.Item("fecIniIncapRadi")
                fecFinIncapRadi = Request.QueryString.Item("fecFinIncapRadi")
                diasIncapRadi = Request.QueryString.Item("diasIncapRadi")

                If numRadWeb <> "" Then
                    Me.divNota.Visible = True
                    Me.lblMensaje.Text = "Su incapacidad cuenta con " & diasIncapRadi & " días que empieza el día " & fecIniIncapRadi & " hasta el día " & fecFinIncapRadi & " se terminó correctamente bajo el número de solicitud: " & numRadWeb & "."
                    Me.lblNota.Text = "Nota: Por favor guardar los documentos originales de la incapacidad y sus anexos por si son requeridos."
                Else
                    Me.divNota.Visible = False
                    Me.lblMensaje.Text = "Ocurrió un error y no se logró radicar su incapacidad, por favor comuníquese con gestión humana."
                End If

            End If

        Catch ex As Exception
            Me.lblMensaje.Text = "Ocurrió un error y no se logró radicar su incapacidad, por favor comuníquese con gestión humana."
        End Try

    End Sub

    Protected Sub btnGuardarPdf_Click(sender As Object, e As EventArgs) Handles btnGuardarPdf.Click

    End Sub

End Class