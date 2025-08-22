Public Class InicioForm
    Inherits System.Web.UI.Page

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

    End Sub


#Region "Acciones objetos"

    Protected Sub btnRadNueva_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRadNueva.Click
        Try
            Response.Redirect("~/RadicacionIncapacidad.aspx", False)
        Catch ex As Exception

        End Try
    End Sub

    Protected Sub btnRadComple_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRadComple.Click
        Try
            Response.Redirect("~/RegistrarDocumentos.aspx", False)
        Catch ex As Exception

        End Try
    End Sub



#End Region

End Class