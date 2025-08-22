Public Class frmError
    Inherits System.Web.UI.Page

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        Try

            Me.lblMensaje.Text = "Se ha presentado un error en la aplicación."
            Me.lblOpcion.Text = "En la opcion " + Session("OpcionError")
            Me.lblError.Text = "ERROR - " + Session("MensajeError")

        Catch ex As Exception
            Session("MensajeError") = ex.Message
            Session("OpcionError") = "Error -- Page_Load"
            Response.Redirect("~/frmError.aspx")
        End Try

    End Sub

End Class